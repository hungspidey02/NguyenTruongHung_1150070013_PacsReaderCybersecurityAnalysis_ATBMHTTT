"""Generate the 15-slide final presentation for:
'The anatomy of an access control reader: a cybersecurity perspective'
(Jones, Williams, Anthi, Journal of Cybersecurity, 2026)
using verified data from analysis_summary.json.
"""

import json
from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.chart.data import CategoryChartData

# Palette
NAVY = RGBColor(15, 41, 66)       # #0F2942
BLUE = RGBColor(29, 78, 216)      # #1D4ED8
LIGHT_BLUE = RGBColor(219, 234, 254)
TEAL = RGBColor(13, 148, 136)     # #0D9488
LIGHT_TEAL = RGBColor(204, 251, 241)
AMBER = RGBColor(217, 119, 6)     # #D97706
LIGHT_AMBER = RGBColor(254, 243, 199)
RED = RGBColor(220, 38, 38)       # #DC2626
LIGHT_RED = RGBColor(254, 226, 226)
DARK_TEXT = RGBColor(30, 41, 59)  # #1E293B
MUTED = RGBColor(71, 85, 105)     # #475569
BG_LIGHT = RGBColor(248, 250, 252)
CARD_BG = RGBColor(241, 245, 249)
BORDER = RGBColor(203, 213, 225)
WHITE = RGBColor(255, 255, 255)
YELLOW_NODE = RGBColor(254, 240, 138)
GREEN_NODE = RGBColor(187, 247, 208)

FONT = "Segoe UI"


def set_bg(slide, color=BG_LIGHT):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, section_tag, title, slide_num):
    # Top accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.08))
    bar.fill.solid()
    bar.fill.fore_color.rgb = BLUE
    bar.line.fill.background()

    # Section pill
    pill = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.55), Inches(0.24), Inches(3.2), Inches(0.32))
    pill.fill.solid()
    pill.fill.fore_color.rgb = LIGHT_BLUE
    pill.line.fill.background()
    tf = pill.text_frame
    tf.word_wrap = False
    tf.margin_left = Inches(0.1)
    tf.margin_right = Inches(0.1)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.text = section_tag.upper()
    p.font.name = FONT
    p.font.size = Pt(10)
    p.font.bold = True
    p.font.color.rgb = BLUE
    p.alignment = PP_ALIGN.CENTER

    # Slide title
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.58), Inches(12.2), Inches(0.55))
    tf2 = tb.text_frame
    tf2.word_wrap = True
    tf2.margin_left = 0
    tf2.margin_top = 0
    p2 = tf2.paragraphs[0]
    p2.text = title
    p2.font.name = FONT
    p2.font.size = Pt(23)
    p2.font.bold = True
    p2.font.color.rgb = NAVY

    # Subtle divider
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(1.16), Inches(12.23), Inches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = BORDER
    line.line.fill.background()

    # Footer
    ft = slide.shapes.add_textbox(Inches(0.55), Inches(7.12), Inches(9.5), Inches(0.28))
    ft_tf = ft.text_frame
    ft_tf.margin_left = 0
    ft_p = ft_tf.paragraphs[0]
    ft_p.text = "Báo cáo cuối kỳ | Nguồn: Jones, Williams & Anthi (2026), Journal of Cybersecurity, 12(1), 1–22"
    ft_p.font.name = FONT
    ft_p.font.size = Pt(9.5)
    ft_p.font.color.rgb = MUTED

    pg = slide.shapes.add_textbox(Inches(11.8), Inches(7.12), Inches(0.98), Inches(0.28))
    pg_tf = pg.text_frame
    pg_p = pg_tf.paragraphs[0]
    pg_p.text = f"{slide_num} / 15"
    pg_p.font.name = FONT
    pg_p.font.size = Pt(10)
    pg_p.font.bold = True
    pg_p.font.color.rgb = NAVY
    pg_p.alignment = PP_ALIGN.RIGHT


def add_card(slide, left, top, width, height, fill_color=WHITE, border_color=BORDER, radius=0.04):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.adjustments[0] = radius
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def add_card_title(slide, left, top, width, title, accent_color=NAVY, size=14.5):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(0.38))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_top = 0
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = FONT
    p.font.size = Pt(size)
    p.font.bold = True
    p.font.color.rgb = accent_color
    return tb


def add_bullets(slide, left, top, width, height, items, font_size=12.5, space_after=6, text_color=DARK_TEXT):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = 0
    tf.margin_right = 0
    tf.margin_top = 0
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.line_spacing = 1.18
        if isinstance(item, tuple):
            lead, rest = item
            r1 = p.add_run()
            r1.text = "• " + lead + " "
            r1.font.name = FONT
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = NAVY
            r2 = p.add_run()
            r2.text = rest
            r2.font.name = FONT
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = text_color
        else:
            p.text = "• " + item
            p.font.name = FONT
            p.font.size = Pt(font_size)
            p.font.color.rgb = text_color
    return tb


def add_box(slide, left, top, width, height, text, fill_color, border_color=NAVY, text_color=NAVY, font_size=11, bold=True, dashed=False):
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    shape.adjustments[0] = 0.08
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill_color
    if border_color:
        shape.line.color.rgb = border_color
        shape.line.width = Pt(1.2)
    else:
        shape.line.fill.background()
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.06)
    tf.margin_right = Inches(0.06)
    tf.margin_top = Inches(0.04)
    tf.margin_bottom = Inches(0.04)
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = FONT
    p.font.size = Pt(font_size)
    p.font.bold = bold
    p.font.color.rgb = text_color
    p.alignment = PP_ALIGN.CENTER
    return shape


def style_table(table, col_widths, header_bg=NAVY, font_size=10.5):
    for i, w in enumerate(col_widths):
        table.columns[i].width = Inches(w)
    for r_idx, row in enumerate(table.rows):
        for c_idx, cell in enumerate(row.cells):
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_left = Inches(0.08)
            cell.margin_right = Inches(0.08)
            cell.margin_top = Inches(0.04)
            cell.margin_bottom = Inches(0.04)
            cell.fill.solid()
            if r_idx == 0:
                cell.fill.fore_color.rgb = header_bg
            elif r_idx % 2 == 1:
                cell.fill.fore_color.rgb = WHITE
            else:
                cell.fill.fore_color.rgb = CARD_BG
            for p in cell.text_frame.paragraphs:
                p.font.name = FONT
                p.font.size = Pt(font_size if r_idx > 0 else font_size + 0.5)
                p.font.bold = (r_idx == 0 or c_idx == 0)
                p.font.color.rgb = WHITE if r_idx == 0 else DARK_TEXT


def main():
    root = Path(__file__).resolve().parent.parent
    summary_path = root / "data" / "analysis_summary.json"
    data = json.loads(summary_path.read_text(encoding="utf-8"))

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # =========================================================================
    # SLIDE 1: TRANG BÌA
    # =========================================================================
    s1 = prs.slides.add_slide(blank)
    set_bg(s1, NAVY)

    # Decorative side strip
    strip = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.32), Inches(7.5))
    strip.fill.solid()
    strip.fill.fore_color.rgb = TEAL
    strip.line.fill.background()

    # Top badge
    badge = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.9), Inches(0.75), Inches(5.3), Inches(0.42))
    badge.fill.solid()
    badge.fill.fore_color.rgb = BLUE
    badge.line.fill.background()
    btf = badge.text_frame
    bp = btf.paragraphs[0]
    bp.text = "BÁO CÁO CUỐI KỲ  •  JOURNAL OF CYBERSECURITY (2026)"
    bp.font.name = FONT
    bp.font.size = Pt(11.5)
    bp.font.bold = True
    bp.font.color.rgb = WHITE
    bp.alignment = PP_ALIGN.CENTER

    # Main Title
    tbox = s1.shapes.add_textbox(Inches(0.9), Inches(1.45), Inches(11.6), Inches(1.8))
    ttf = tbox.text_frame
    ttf.word_wrap = True
    p_en = ttf.paragraphs[0]
    p_en.text = "The Anatomy of an Access Control Reader:\nA Cybersecurity Perspective"
    p_en.font.name = FONT
    p_en.font.size = Pt(34)
    p_en.font.bold = True
    p_en.font.color.rgb = WHITE
    p_en.space_after = Pt(10)

    p_vi = ttf.add_paragraph()
    p_vi.text = "(Giải phẫu đầu đọc kiểm soát truy cập dưới góc nhìn An ninh mạng &\nĐề xuất mô hình đánh giá rủi ro định lượng kết hợp)"
    p_vi.font.name = FONT
    p_vi.font.size = Pt(17)
    p_vi.font.color.rgb = RGBColor(148, 163, 184)

    # Info card on cover
    add_card(s1, 0.9, 4.05, 11.5, 2.55, fill_color=RGBColor(23, 55, 88), border_color=TEAL, radius=0.04)
    info_tb = s1.shapes.add_textbox(Inches(1.25), Inches(4.25), Inches(10.8), Inches(2.2))
    itf = info_tb.text_frame
    itf.word_wrap = True
    cover_lines = [
        ("Bài báo gốc:", "Peter Jones, Lowri Williams, Eirini Anthi — Cardiff University (Journal of Cybersecurity, Vol. 12(1), 2026)"),
        ("SVTH:", "[Điền Họ và tên sinh viên]        •        MSSV: [Điền MSSV]        •        Lớp: [Điền Lớp]"),
        ("GVHD:", "[Điền Giảng viên hướng dẫn]"),
        ("Đơn vị:", "[Điền Tên Trường / Khoa]"),
    ]
    for idx, (k, v) in enumerate(cover_lines):
        p = itf.paragraphs[0] if idx == 0 else itf.add_paragraph()
        p.space_after = Pt(8)
        r1 = p.add_run()
        r1.text = k + " "
        r1.font.name = FONT
        r1.font.size = Pt(13.5)
        r1.font.bold = True
        r1.font.color.rgb = RGBColor(94, 234, 212)
        r2 = p.add_run()
        r2.text = v
        r2.font.name = FONT
        r2.font.size = Pt(13.5)
        r2.font.color.rgb = WHITE

    # =========================================================================
    # SLIDE 2: NỘI DUNG TRÌNH BÀY (OUTLINE)
    # =========================================================================
    s2 = prs.slides.add_slide(blank)
    set_bg(s2)
    add_header(s2, "Lộ trình báo cáo", "Nội dung trình bày", 2)

    sections = [
        ("01", "Tổng quan bài báo gốc (2026)", "Bối cảnh hệ thống kiểm soát truy cập vật lý (PACS), kiến trúc đầu đọc, mục tiêu và mô hình gốc (Fig. 24, Fig. 25).", BLUE),
        ("02", "Phân tích mô hình & Hạn chế", "Đánh giá kết quả định tính theo bộ ba CIA; chỉ rõ giới hạn về dữ liệu datasheet và giới hạn mô hình phân loại 2 màu.", AMBER),
        ("03", "Làm sạch dữ liệu & Mô hình kết hợp", "Đối chiếu & chuẩn hóa dữ liệu 16 đầu đọc (Table 1); kết hợp mô hình gốc với tầng chấm điểm rủi ro định lượng CIA & định hướng ML/SHAP.", TEAL),
        ("04", "Kết quả chạy lại dữ liệu & Hướng phát triển", "Thống kê đối chiếu trước/sau làm sạch, áp dụng mô hình kết hợp trên 16 đầu đọc, case study Wiegand vs OSDP và định hướng thực nghiệm.", NAVY),
    ]
    coords = [(0.6, 1.55), (6.8, 1.55), (0.6, 4.3), (6.8, 4.3)]
    for (num, heading, desc, col), (lx, ty) in zip(sections, coords):
        add_card(s2, lx, ty, 5.9, 2.4, WHITE, BORDER)
        num_box = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(lx + 0.25), Inches(ty + 0.28), Inches(0.85), Inches(0.85))
        num_box.fill.solid()
        num_box.fill.fore_color.rgb = col
        num_box.line.fill.background()
        ntf = num_box.text_frame
        np = ntf.paragraphs[0]
        np.text = num
        np.font.name = FONT
        np.font.size = Pt(24)
        np.font.bold = True
        np.font.color.rgb = WHITE
        np.alignment = PP_ALIGN.CENTER

        add_card_title(s2, lx + 1.3, ty + 0.3, 4.35, heading, col, size=16)
        tb = s2.shapes.add_textbox(Inches(lx + 1.3), Inches(ty + 0.8), Inches(4.35), Inches(1.4))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = 0
        p = tf.paragraphs[0]
        p.text = desc
        p.font.name = FONT
        p.font.size = Pt(12.5)
        p.font.color.rgb = DARK_TEXT
        p.line_spacing = 1.25

    # =========================================================================
    # SLIDE 3: TỔNG QUAN BÀI BÁO GỐC
    # =========================================================================
    s3 = prs.slides.add_slide(blank)
    set_bg(s3)
    add_header(s3, "Phần 1 • Tổng quan bài báo", "Tổng quan bài báo gốc (Journal of Cybersecurity, 2026)", 3)

    # Left metadata card
    add_card(s3, 0.55, 1.4, 4.8, 5.45, WHITE, BORDER)
    add_card_title(s3, 0.8, 1.6, 4.3, "Thông tin xuất bản", BLUE, 15)
    add_bullets(s3, 0.8, 2.05, 4.3, 4.5, [
        ("Tên:", "The anatomy of an access control reader: a cybersecurity perspective"),
        ("Tác giả:", "Peter Jones, Lowri Williams, Eirini Anthi (Cardiff University, UK)"),
        ("Tạp chí:", "Journal of Cybersecurity (Oxford), 2026, Vol. 12(1), pp. 1–22"),
        ("Loại bài:", "Review Article (Nhận 28/07/2025; Chấp nhận 18/02/2026)"),
        ("Phạm vi:", "16 đầu đọc doanh nghiệp từ 6 hãng (HID, 3millID, Allegion, Farpointe, STid, WaveLynx)"),
    ], font_size=12, space_after=8)

    # Right top card: Problem
    add_card(s3, 5.6, 1.4, 7.15, 2.55, WHITE, BORDER)
    add_card_title(s3, 5.85, 1.58, 6.7, "Vấn đề nghiên cứu", RED, 15)
    add_bullets(s3, 5.85, 2.0, 6.65, 1.85, [
        ("Vòng đời dài (7–10 năm):", "Nhiều đầu đọc triển khai từ thập kỷ trước chưa được đánh giá an ninh định kỳ nên dễ bị vượt qua."),
        ("Nghiên cứu rời rạc:", "Các công trình trước chỉ phân tích riêng lẻ từng loại thẻ (MIFARE, iCLASS) hoặc giao thức (Wiegand), thiếu góc nhìn tích hợp toàn đầu đọc."),
        ("Thiếu chuẩn kiểm thử:", "Chưa có phương pháp penetration testing chuẩn hóa cho đầu đọc; việc đánh giá còn mang tính tự phát."),
    ], font_size=12, space_after=6)

    # Right bottom card: Objective
    add_card(s3, 5.6, 4.15, 7.15, 2.7, WHITE, BORDER)
    add_card_title(s3, 5.85, 4.33, 6.7, "Mục tiêu & Đóng góp của bài báo", TEAL, 15)
    add_bullets(s3, 5.85, 4.75, 6.65, 1.95, [
        ("Tổng hợp công nghệ (Table 1):", "Phân tích datasheet 16 đầu đọc thương mại đại diện cho 3 thế hệ (125 kHz, iCLASS/SC, đa công nghệ/Mobile)."),
        ("Mô hình giải phẫu (Table 2, Fig. 24):", "Xây dựng mô hình chức năng tổng quát thể hiện luồng dữ liệu qua các giao diện vào/ra."),
        ("Mô hình kẻ tấn công (Fig. 25):", "Ánh xạ 7 câu hỏi trinh sát và 2 vector khai thác chính làm nền tảng khung đánh giá rủi ro."),
    ], font_size=12, space_after=6)

    # =========================================================================
    # SLIDE 4: KIẾN TRÚC HỆ THỐNG & MÔ HÌNH GIẢI PHẪU CHỨC NĂNG GỐC
    # =========================================================================
    s4 = prs.slides.add_slide(blank)
    set_bg(s4)
    add_header(s4, "Phần 1 • Mô hình gốc", "Bối cảnh PACS (Fig. 1) & Giải phẫu đầu đọc (Table 2, Fig. 24)", 4)

    # Left: System context (Fig. 1)
    add_card(s4, 0.55, 1.4, 4.15, 5.45, WHITE, BORDER)
    add_card_title(s4, 0.78, 1.58, 3.7, "Kiến trúc PACS điển hình (Fig. 1)", BLUE, 14)
    add_box(s4, 0.95, 2.1, 3.35, 0.55, "1. Cardholder (Thẻ / Mobile / Sinh trắc)", LIGHT_BLUE, BLUE, NAVY, 10.5)
    add_box(s4, 0.95, 2.85, 3.35, 0.65, "2. Access Control Reader\n(Đọc định danh & hiển thị trạng thái)", RGBColor(224, 231, 255), BLUE, NAVY, 10.5)
    add_box(s4, 0.95, 3.75, 3.35, 0.65, "3. Access Control Unit (ACU)\n(Quyết định mở cửa cục bộ - OT)", LIGHT_TEAL, TEAL, NAVY, 10.5)
    add_box(s4, 0.95, 4.65, 3.35, 0.65, "4. Access Control Server & Client\n(Cơ sở dữ liệu gốc qua mạng IP - IT)", CARD_BG, NAVY, NAVY, 10.5)

    add_bullets(s4, 0.78, 5.5, 3.7, 1.2, [
        ("Ranh giới IT–OT:", "Đầu đọc & ACU nằm ở lớp OT dễ tiếp cận vật lý; Server nằm ở lớp IT."),
        ("Điểm yếu cố hữu:", "ACU chỉ kiểm tra 'số thẻ' nhận được, không tự biết thẻ là thật hay giả."),
    ], font_size=10.5, space_after=4)

    # Right: Fig. 24 Vector Diagram
    add_card(s4, 4.95, 1.4, 7.83, 5.45, WHITE, BORDER)
    add_card_title(s4, 5.2, 1.58, 7.3, "Mô hình giải phẫu chức năng đầu đọc (Fig. 24 & Table 2)", NAVY, 14)

    # Center Microcontroller (center x = 8.85, center y = 4.025)
    add_box(s4, 7.75, 3.45, 2.2, 1.15, "Microcontroller\n(Trung tâm xử lý\nInput / Output)", NAVY, NAVY, WHITE, 11.5)

    # External Inputs (Left, centered around y=4.025)
    add_box(s4, 5.15, 2.98, 2.15, 2.1, "External Inputs\n\n• 125 kHz Proximity\n• Smart Contactless\n• Mobile Credential\n• Other (MagStripe)", LIGHT_BLUE, BLUE, NAVY, 10)
    # External Outputs (Right, centered around y=4.025)
    add_box(s4, 10.4, 2.98, 2.15, 2.1, "External Outputs\n\n• Wiegand\n• Clock / Data\n• OSDP (RS-485)\n• SSCP / Other", LIGHT_TEAL, TEAL, NAVY, 10)
    # Internal Outputs (Top)
    add_box(s4, 7.45, 2.02, 2.8, 1.0, "Internal Outputs (Giao diện người dùng)\nLED  •  Buzzer/Speaker  •  Text Display", CARD_BG, MUTED, DARK_TEXT, 10)
    # Internal Inputs (Bottom)
    add_box(s4, 7.45, 5.02, 2.8, 1.0, "Internal Inputs (Nội bộ)\nKeypad  •  Biometric  •  Tamper  •  Other", CARD_BG, MUTED, DARK_TEXT, 10)

    # Connector arrows around Microcontroller
    for shp_type, lx, ty, w, h in [
        (MSO_SHAPE.RIGHT_ARROW, 7.36, 3.88, 0.32, 0.28),
        (MSO_SHAPE.RIGHT_ARROW, 10.02, 3.88, 0.32, 0.28),
        (MSO_SHAPE.UP_ARROW, 8.71, 3.08, 0.28, 0.30),
        (MSO_SHAPE.UP_ARROW, 8.71, 4.66, 0.28, 0.30),
    ]:
        arr4 = s4.shapes.add_shape(shp_type, Inches(lx), Inches(ty), Inches(w), Inches(h))
        arr4.fill.solid()
        arr4.fill.fore_color.rgb = BLUE
        arr4.line.fill.background()

    # Note at bottom of card
    nt = s4.shapes.add_textbox(Inches(5.2), Inches(6.18), Inches(7.35), Inches(0.55))
    ntf = nt.text_frame
    ntf.word_wrap = True
    np = ntf.paragraphs[0]
    np.text = "Table 2: Mọi thành phần đều được phân loại theo 2 trục (Internal / External) × (Input / Output). Một đầu đọc tối thiểu cần ít nhất 1 External Input và 1 External Output."
    np.font.name = FONT
    np.font.size = Pt(10.5)
    np.font.italic = True
    np.font.color.rgb = MUTED

    # =========================================================================
    # SLIDE 5: MÔ HÌNH GÓC NHÌN KẺ TẤN CÔNG GỐC (FIG. 25)
    # =========================================================================
    s5 = prs.slides.add_slide(blank)
    set_bg(s5)
    add_header(s5, "Phần 1 • Mô hình tấn công gốc", "Mô hình góc nhìn kẻ tấn công & 7 câu hỏi trinh sát (Fig. 25)", 5)

    # Left: 7 Reconnaissance Questions grouped by interface
    add_card(s5, 0.55, 1.4, 7.55, 5.45, WHITE, BORDER)
    add_card_title(s5, 0.8, 1.58, 7.0, "7 câu hỏi trinh sát theo bề mặt giao diện (Fig. 25)", NAVY, 14.5)

    # Air Interface
    add_card(s5, 0.8, 2.08, 7.05, 2.0, RGBColor(254, 252, 232), AMBER, 0.03)
    add_card_title(s5, 0.98, 2.15, 6.7, "A. Giao diện không dây (Air Interface — Card / Mobile ↔ Reader)", AMBER, 12.5)
    add_bullets(s5, 0.98, 2.48, 6.7, 1.5, [
        ("Q1:", "Thẻ có thể bị đánh cắp/mượn tạm để truy cập hoặc phân tích không?"),
        ("Q2:", "Thẻ có thể bị nhân bản (cloning) hay giả lập (spoofing) qua Proxmark 3? [125kHz, MIFARE Classic = Vàng]"),
        ("Q3:", "Thông tin có bị rò rỉ trên giao diện vô tuyến (air interface) khi đọc/truyền không?"),
        ("Q4:", "Thông tin xác thực di động (Mobile BLE/NFC) có thể bị giả mạo không? [Xanh - Cần nghiên cứu thêm]"),
    ], font_size=10.8, space_after=3)

    # Panel Interface
    add_card(s5, 0.8, 4.2, 7.05, 1.35, RGBColor(240, 253, 244), TEAL, 0.03)
    add_card_title(s5, 0.98, 4.27, 6.7, "B. Giao diện bảng điều khiển (Panel Interface — Reader ↔ ACU)", TEAL, 12.5)
    add_bullets(s5, 0.98, 4.6, 6.7, 0.9, [
        ("Q5:", "Dữ liệu có bị rò rỉ trên đường truyền tới ACU? [Wiegand, Clock/Data = Vàng; OSDP/SSCP = Xanh]"),
        ("Q6:", "Có thể chèn/phát lại dữ liệu thẻ giả trên bus kết nối tới ACU (BLE Key / MitM) không?"),
    ], font_size=10.8, space_after=3)

    # Internal
    add_card(s5, 0.8, 5.68, 7.05, 0.98, CARD_BG, MUTED, 0.03)
    add_card_title(s5, 0.98, 5.74, 6.7, "C. Giao diện nội bộ (Internal Inputs)", NAVY, 12.5)
    add_bullets(s5, 0.98, 6.06, 6.7, 0.55, [
        ("Q7:", "Bàn phím có chế độ 'PIN-only credential' (cửa hậu) hoặc mã PIN bảo trì mặc định không? [Vàng]"),
    ], font_size=10.8, space_after=2)

    # Right: 2 Exploitation vectors & Color coding meaning
    add_card(s5, 8.35, 1.4, 4.43, 5.45, WHITE, BORDER)
    add_card_title(s5, 8.6, 1.58, 3.9, "2 hướng khai thác & Quy ước màu", BLUE, 14.5)

    add_box(s5, 8.6, 2.1, 3.93, 0.6, "Màu VÀNG: Công nghệ dễ bị tấn công\n(125kHz, Wiegand, Clock/Data, Keypad)", YELLOW_NODE, AMBER, DARK_TEXT, 10.5)
    add_box(s5, 8.6, 2.85, 3.93, 0.6, "Màu XANH: Cần nghiên cứu/kiểm chứng thêm\n(Smart Contactless, Mobile, OSDP, SSCP)", GREEN_NODE, TEAL, DARK_TEXT, 10.5)

    add_card_title(s5, 8.6, 3.7, 3.9, "2 vector tấn công chính (tr. 19):", RED, 13)
    add_bullets(s5, 8.6, 4.1, 3.93, 2.6, [
        ("1. Credential Attack:", "Dùng thẻ đánh cắp, thẻ nhân bản hoặc thiết bị giả lập trình trực tiếp trước đầu đọc; không cần chạm phần cứng hệ thống."),
        ("2. Panel Attack:", "Can thiệp đường dây Reader–ACU (gắn thiết bị như BLE Key $35 lên bus Wiegand để nghe lén & phát lại từ xa; hoặc MitM trên RS-485 nếu lộ khóa)."),
    ], font_size=11.5, space_after=8)

    # =========================================================================
    # SLIDE 6: HẠN CHẾ CỦA BÀI BÁO GỐC (ĐỂ PHÁT TRIỂN)
    # =========================================================================
    s6 = prs.slides.add_slide(blank)
    set_bg(s6)
    add_header(s6, "Phần 2 • Phân tích giới hạn", "Hạn chế của bài báo gốc về Dữ liệu và Mô hình", 6)

    # Data limitations
    add_card(s6, 0.55, 1.4, 5.95, 5.45, WHITE, RED)
    add_card_title(s6, 0.85, 1.62, 5.35, "1. Giới hạn về Dữ liệu (Cần làm sạch & chuẩn hóa)", RED, 15.5)
    add_bullets(s6, 0.85, 2.15, 5.35, 4.5, [
        ("Chỉ dựa trên datasheet công khai (2022–2024):", "Tác giả không kiểm thử phần cứng/lưu lượng thực tế (live testing); cấu trúc datasheet giữa 6 hãng không đồng nhất."),
        ("Sai lệch giữa Table 1 và văn bản (tr. 7–10):", "Table 1 bỏ sót một số tính năng có ở biến thể/module (R10, RKLB40, Signo 20K, ET-10) và bị lệch cột ở WaveLynx ET-25 (đánh dấu SSCP thay vì OSDP)."),
        ("Thiếu minh bạch kỹ thuật (Black-box):", "Cả 5 hãng hỗ trợ Mobile Credential đều không công bố chi tiết giao thức; HID SEOS và SSCP cũng đóng tài liệu."),
        ("Không có dữ liệu thực nghiệm có nhãn:", "Chưa có tập mẫu lưu lượng tấn công hay nhật ký lỗ hổng (CVE) để chạy huấn luyện học máy."),
    ], font_size=12, space_after=10)

    # Model limitations
    add_card(s6, 6.8, 1.4, 5.95, 5.45, WHITE, AMBER)
    add_card_title(s6, 7.1, 1.62, 5.35, "2. Giới hạn về Mô hình & Thuật toán đánh giá", AMBER, 15.5)
    add_bullets(s6, 7.1, 2.15, 5.35, 4.5, [
        ("Đánh giá thuần định tính (2 mức Vàng/Xanh):", "Mô hình Fig. 25 chỉ phân nhóm sơ bộ công nghệ dễ vỡ vs cần khảo sát thêm, chưa có điểm rủi ro định lượng."),
        ("Thiếu trọng số theo bộ ba CIA:", "Chưa kết hợp mức độ suy giảm Confidentiality – Integrity – Availability của từng giao diện thành chỉ số rủi ro tổng hợp cho từng đầu đọc."),
        ("Bỏ qua rủi ro tương thích ngược:", "Chưa lượng hóa việc đầu đọc hiện đại (VD: Signo 20K, ET-25) vẫn bật đồng thời 125 kHz & Wiegand làm tăng bề mặt tấn công."),
        ("Chưa tự động hóa & giải thích:", "Việc áp dụng khung đánh giá (tr. 19–20) còn thủ công theo kịch bản đơn lẻ, chưa có tầng xếp hạng tự động hay giải thích đóng góp đặc trưng (XAI/SHAP)."),
    ], font_size=12, space_after=10)

    # =========================================================================
    # SLIDE 7: KẾT QUẢ PHÂN TÍCH ĐỊNH TÍNH GỐC TRONG BÀI BÁO
    # =========================================================================
    s7 = prs.slides.add_slide(blank)
    set_bg(s7)
    add_header(s7, "Phần 2 • Kết quả bài báo gốc", "Tổng hợp đánh giá CIA & Case Study từ bài báo gốc", 7)

    # CIA Table from pp. 10-17
    rows_cia = [
        ["Nhóm công nghệ", "Confidentiality (Bảo mật)", "Integrity (Toàn vẹn)", "Availability (Sẵn sàng)", "Kết luận an ninh gốc"],
        ["125 kHz Proximity", "Không (Plaintext)", "Tối thiểu (Parity bit)", "Thấp (Dễ DoS chặn thẻ)", "Dễ clone/spoof (Proxmark3)"],
        ["Smart Contactless (Cũ)\nLEGIC Prime, MIFARE Classic, iCLASS", "Yếu (Crypto1/DES bị bẻ)", "Cơ bản (ISO 14443-3)", "Khá (Anticollision)", "Không còn an toàn"],
        ["Smart Contactless (Mới)\nDESFire EV2/EV3, SEOS, Advant", "Cao (AES / 3DES / SEAL-5)", "Cao (ISO 14443-4 block)", "Tốt (Anticollision)", "Chưa có công bố phá vỡ (1/2024)"],
        ["Mobile Credential\n(NFC / BLE)", "Giả định mã hóa (Hãng ẩn spec)", "BLE Link Layer / ISO", "Phụ thuộc Master–Slave\n(Có DoS trên HID BLE)", "Bề mặt mới, thiếu minh bạch"],
        ["Wiegand & Clock/Data", "Không (Plaintext, BLE Key)", "Tối thiểu (2 bit parity lỗi)", "Trung bình (Cắt/nối tắt dây)", "Rất dễ nghe lén & phát lại"],
        ["OSDP (IEC 60839-11-5) & SSCP", "Cao khi bật Secure Channel\n(AES-128)", "Cao (CMAC / HMAC)", "Trung bình (Chập bus RS-485,\ncó giám sát polling/tamper)", "Chuẩn khuyến nghị (Best practice)"],
    ]
    tbl_shape = s7.shapes.add_table(len(rows_cia), 5, Inches(0.55), Inches(1.4), Inches(12.23), Inches(4.25))
    tbl = tbl_shape.table
    for r_i, row in enumerate(rows_cia):
        for c_i, val in enumerate(row):
            tbl.cell(r_i, c_i).text = val
    style_table(tbl, [2.75, 2.35, 2.25, 2.48, 2.4], NAVY, 10)

    # Bottom Case Study card (pp. 19-20)
    add_card(s7, 0.55, 5.82, 12.23, 1.1, LIGHT_BLUE, BLUE, 0.03)
    add_card_title(s7, 0.8, 5.9, 11.7, "Minh họa áp dụng trong bài báo gốc (Demonstrative Application, tr. 19–20):", BLUE, 12.5)
    add_bullets(s7, 0.8, 6.23, 11.7, 0.65, [
        ("So sánh định tính 2 cấu hình trên đầu đọc đa công nghệ (125 kHz + Smart Contactless):", "Chuyển từ Wiegand sang OSDP Secure Channel giúp giảm rủi ro Confidentiality & Integrity trên đường truyền ACU, nhưng rủi ro Availability vật lý trên bus RS-485 vẫn còn."),
    ], font_size=11, space_after=2)

    # =========================================================================
    # SLIDE 8: HƯỚNG KẾ THỪA VÀ PHÁT TRIỂN
    # =========================================================================
    s8 = prs.slides.add_slide(blank)
    set_bg(s8)
    add_header(s8, "Phần 3 • Định hướng phát triển", "Hướng kế thừa bài báo gốc & Đề xuất giải quyết giới hạn", 8)

    # Left: Inherit
    add_card(s8, 0.55, 1.45, 5.8, 5.35, WHITE, BLUE)
    add_card_title(s8, 0.85, 1.68, 5.2, "Kế thừa từ bài báo gốc (Jones et al., 2026)", BLUE, 15.5)
    add_bullets(s8, 0.85, 2.2, 5.2, 4.3, [
        ("Cơ sở dữ liệu Table 1:", "Giữ nguyên tập 16 đầu đọc thương mại thuộc 6 hãng sản xuất làm chuẩn đối chứng."),
        ("Khung giải phẫu Fig. 24 & Table 2:", "Bảo toàn phân tách 4 nhóm External/Internal × Input/Output quanh Microcontroller."),
        ("Mô hình kẻ tấn công Fig. 25:", "Kế thừa 7 câu hỏi trinh sát theo 3 vùng (Air, Panel, Internal UI) và 2 vector tấn công."),
        ("Phân tích CIA (tr. 10–17):", "Sử dụng trực tiếp kết luận bảo mật của 125 kHz, Smart Contactless, Mobile, Wiegand, OSDP/SSCP."),
    ], font_size=12.5, space_after=10)

    # Arrow between cards
    arr = s8.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(6.48), Inches(3.85), Inches(0.42), Inches(0.5))
    arr.fill.solid()
    arr.fill.fore_color.rgb = TEAL
    arr.line.fill.background()

    # Right: Develop
    add_card(s8, 7.0, 1.45, 5.78, 5.35, WHITE, TEAL)
    add_card_title(s8, 7.3, 1.68, 5.2, "Nội dung phát triển khắc phục giới hạn", TEAL, 15.5)
    add_bullets(s8, 7.3, 2.2, 5.2, 4.3, [
        ("1. Làm sạch & chuẩn hóa dữ liệu:", "Đối chiếu chéo Table 1 với văn bản Datasheet (tr. 7–9) để sửa lệch cột, bổ sung tính năng bị thiếu và tách rõ mặc định vs mở rộng."),
        ("2. Lượng hóa mô hình gốc (CIA Scoring):", "Chuyển đánh giá 2 màu Vàng/Xanh thành thang điểm phơi nhiễm bề mặt tấn công (0–10) dựa trên 3 trục Air + Panel + UI."),
        ("3. Phản ánh rủi ro tương thích ngược:", "Phát hiện nghịch lý đầu đọc đa công nghệ vẫn có điểm phơi nhiễm cao nếu không tắt 125 kHz và Wiegand."),
        ("4. Kiến trúc mở rộng ML & SHAP:", "Chuẩn hóa ma trận 12 đặc trưng sẵn sàng cho bước huấn luyện mô hình phân loại & giải thích SHAP khi có dữ liệu kiểm thử."),
    ], font_size=12, space_after=8)

    # =========================================================================
    # SLIDE 9: THU THẬP, ĐỐI CHIẾU & LÀM SẠCH DỮ LIỆU
    # =========================================================================
    s9 = prs.slides.add_slide(blank)
    set_bg(s9)
    add_header(s9, "Phần 3 • Xử lý & Làm sạch dữ liệu", "Kiểm tra, đối chiếu & làm sạch dữ liệu Table 1", 9)

    # Top 3 KPI mini-cards
    kpis = [
        ("6 Hãng sản xuất", "HID (6), 3millID (2), Allegion (2), Farpointe (2), STid (2), WaveLynx (2)", BLUE),
        ("16 Đầu đọc × 12 Đặc trưng", "3 Credential + Other | 4 Transmission | 4 UI", TEAL),
        ("5 Bản ghi được làm sạch", "Đối chiếu trực tiếp Table 1 (tr. 10) với mô tả Datasheet (tr. 7–9)", AMBER),
    ]
    for idx, (kt, kd, kc) in enumerate(kpis):
        lx = 0.55 + idx * 4.15
        add_card(s9, lx, 1.38, 3.93, 1.15, WHITE, kc)
        add_card_title(s9, lx + 0.18, 1.48, 3.6, kt, kc, 13.5)
        tb = s9.shapes.add_textbox(Inches(lx + 0.18), Inches(1.88), Inches(3.6), Inches(0.55))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = 0
        p = tf.paragraphs[0]
        p.text = kd
        p.font.name = FONT
        p.font.size = Pt(10.5)
        p.font.color.rgb = DARK_TEXT

    # Cleaning Table
    clean_rows = [
        ["Đầu đọc (Reader)", "Giá trị Table 1 gốc (tr. 10)", "Mô tả trong văn bản bài báo (tr. 7–9)", "Hành động làm sạch áp dụng"],
        ["HID iCLASS SE R10", "SC | W, C | L, B", "Biến thể sau đọc thêm 125 kHz và hỗ trợ OSDP (tr. 7)", "Bổ sung 125 = 1, OSDP = 1 (theo biến thể)"],
        ["HID iCLASS SE RKLB40", "SC, Finger | W, C | L, B, T", "Có module cắm thêm OSDP và bàn phím Keypad (tr. 7)", "Bổ sung OSDP = 1, Keypad = 1"],
        ["HID Signo 20K Reader", "BT, SC, 125 | W | L, B", "Văn bản tr. 7 nêu rõ có Keypad ('20K' & mô tả)", "Bổ sung Keypad = 1"],
        ["WaveLynx ET-10", "BT, SC, 125 | W, O | L, B", "Truyền qua Wiegand, Clock & Data, và OSDP (tr. 9)", "Bổ sung Clock & Data = 1"],
        ["WaveLynx ET-25", "BT, SC, 125 | W, S | L, B, K", "Hỗ trợ W, C, O; không hỗ trợ SSCP (lỗi lệch cột, tr. 9)", "Sửa SSCP = 0 → OSDP = 1; thêm C = 1"],
    ]
    ct_shape = s9.shapes.add_table(len(clean_rows), 4, Inches(0.55), Inches(2.72), Inches(12.23), Inches(3.4))
    ct = ct_shape.table
    for r_i, row in enumerate(clean_rows):
        for c_i, val in enumerate(row):
            ct.cell(r_i, c_i).text = val
    style_table(ct, [2.45, 2.55, 4.13, 3.1], NAVY, 10)

    # Bottom note
    add_card(s9, 0.55, 6.26, 12.23, 0.65, CARD_BG, BORDER, 0.03)
    nt2 = s9.shapes.add_textbox(Inches(0.75), Inches(6.36), Inches(11.8), Inches(0.45))
    p = nt2.text_frame.paragraphs[0]
    p.text = "Nguyên tắc minh bạch: Mọi điều chỉnh đều đối chiếu nguyên văn bài báo gốc và lưu tách biệt hai bộ (Raw Table 1 vs Cleaned Table 1) trong script Python analyze_paper_data.py."
    p.font.name = FONT
    p.font.size = Pt(10.8)
    p.font.bold = True
    p.font.color.rgb = NAVY

    # =========================================================================
    # SLIDE 10: KẾT QUẢ CHẠY LẠI THỐNG KÊ DỮ LIỆU TABLE 1
    # =========================================================================
    s10 = prs.slides.add_slide(blank)
    set_bg(s10)
    add_header(s10, "Phần 4 • Kết quả thống kê dữ liệu", "Chạy lại thống kê tỷ lệ công nghệ trên 16 đầu đọc (Gốc vs Làm sạch)", 10)

    # Native Clustered Column Chart
    raw_s = data["raw_stats"]
    cln_s = data["clean_stats"]
    cats = ["BT", "SC", "125kHz", "Wiegand", "Clock/Data", "OSDP", "SSCP", "Keypad"]
    keys = ["BT", "SC", "125", "W", "C", "O", "S", "K"]

    chart_data = CategoryChartData()
    chart_data.categories = cats
    chart_data.add_series("Table 1 gốc (%)", [raw_s[k]["pct"] for k in keys])
    chart_data.add_series("Sau làm sạch (%)", [cln_s[k]["pct"] for k in keys])

    c_frame = s10.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.55), Inches(1.4), Inches(8.1), Inches(5.45), chart_data
    )
    chart = c_frame.chart
    chart.has_legend = True
    chart.legend.position = XL_LEGEND_POSITION.TOP
    chart.legend.font.name = FONT
    chart.legend.font.size = Pt(11)
    chart.value_axis.maximum_scale = 110.0
    chart.value_axis.minimum_scale = 0.0
    chart.value_axis.tick_labels.font.name = FONT
    chart.value_axis.tick_labels.font.size = Pt(10)
    chart.category_axis.tick_labels.font.name = FONT
    chart.category_axis.tick_labels.font.size = Pt(10.5)

    plot = chart.plots[0]
    plot.has_data_labels = True
    plot.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    plot.data_labels.number_format = "0.0"
    plot.data_labels.font.name = FONT
    plot.data_labels.font.size = Pt(8.5)
    plot.series[0].format.fill.solid()
    plot.series[0].format.fill.fore_color.rgb = BLUE
    plot.series[1].format.fill.solid()
    plot.series[1].format.fill.fore_color.rgb = TEAL

    # Right Analysis Panel
    add_card(s10, 8.85, 1.4, 3.93, 5.45, WHITE, BORDER)
    add_card_title(s10, 9.08, 1.6, 3.5, "Nhận xét từ dữ liệu chạy lại", NAVY, 14.5)
    add_bullets(s10, 9.08, 2.08, 3.5, 4.6, [
        ("Giao thức kế thừa vẫn áp đảo:", f"Wiegand đạt {cln_s['W']['pct']}% ({cln_s['W']['count']}/16) và 125 kHz đạt {cln_s['125']['pct']}% ({cln_s['125']['count']}/16 sau làm sạch)."),
        ("Tác động của làm sạch:", f"OSDP tăng từ {raw_s['O']['pct']}% (9/16) lên {cln_s['O']['pct']}% (12/16); SSCP giảm từ {raw_s['S']['pct']}% về đúng {cln_s['S']['pct']}% (2/16)."),
        ("Chuẩn hóa UI & Xác thực:", f"Keypad tăng từ {raw_s['K']['pct']}% lên {cln_s['K']['pct']}% (8/16); LED và Buzzer đạt 100% (16/16)."),
        ("Phát hiện quan trọng:", "Tỷ lệ hỗ trợ OSDP cao nhưng phần lớn vẫn giữ song song Wiegand và 125 kHz."),
    ], font_size=11.5, space_after=8)

    # =========================================================================
    # SLIDE 11: PHÂN TÍCH RỦI RO TƯƠNG THÍCH NGƯỢC TRÊN 16 ĐẦU ĐỌC
    # =========================================================================
    s11 = prs.slides.add_slide(blank)
    set_bg(s11)
    add_header(s11, "Phần 4 • Phân tích chuyên sâu", "Phân tích tương thích ngược & Phân tầng rủi ro trên 16 đầu đọc", 11)

    cleaned_rows = data["cleaned_rows"]
    osdp_readers = [r for r in cleaned_rows if r["O"] == 1]
    osdp_with_legacy_panel = sum(1 for r in osdp_readers if r["W"] == 1 or r["C"] == 1)
    osdp_with_125 = sum(1 for r in osdp_readers if r["125"] == 1)
    tier_counts = data["tier_counts"]

    # Left: Stacked/Bar Chart of Tier distribution + Legacy Co-existence
    co_data = CategoryChartData()
    co_data.categories = [
        "Hỗ trợ Wiegand\n(15/16)",
        "Hỗ trợ OSDP\n(12/16)",
        "OSDP vẫn giữ W/C\n(11/12 OSDP)",
        "OSDP vẫn giữ 125kHz\n(7/12 OSDP)",
        "Chỉ OSDP (bỏ W/125)\n(1/16)",
    ]
    co_data.add_series("Số lượng đầu đọc", [
        cln_s["W"]["count"],
        len(osdp_readers),
        osdp_with_legacy_panel,
        osdp_with_125,
        sum(1 for r in cleaned_rows if r["O"] == 1 and r["W"] == 0 and r["C"] == 0 and r["125"] == 0),
    ])
    c11 = s11.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.55), Inches(1.4), Inches(7.1), Inches(5.45), co_data)
    ch11 = c11.chart
    ch11.has_legend = False
    ch11.value_axis.maximum_scale = 18.0
    ch11.value_axis.tick_labels.font.name = FONT
    ch11.value_axis.tick_labels.font.size = Pt(10)
    ch11.category_axis.tick_labels.font.name = FONT
    ch11.category_axis.tick_labels.font.size = Pt(9.5)
    pl11 = ch11.plots[0]
    pl11.has_data_labels = True
    pl11.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    pl11.data_labels.font.name = FONT
    pl11.data_labels.font.size = Pt(11)
    pl11.series[0].format.fill.solid()
    pl11.series[0].format.fill.fore_color.rgb = NAVY

    # Right: Summary Table of Risk Tiers
    add_card(s11, 7.85, 1.4, 4.93, 5.45, WHITE, BORDER)
    add_card_title(s11, 8.1, 1.6, 4.45, "Phân tầng phơi nhiễm trên 16 đầu đọc", NAVY, 14.5)

    tier_tbl_rows = [
        ["Mức phơi nhiễm", "Số lượng", "Tỷ lệ"],
        ["Cao (Legacy / Rủi ro kép)", str(tier_counts["Cao (Legacy / Rủi ro kép)"]), f"{100*tier_counts['Cao (Legacy / Rủi ro kép)']/16:.2f}%"],
        ["Trung bình (Đa giao thức)", str(tier_counts["Trung bình (Đa giao thức chuyển tiếp)"]), f"{100*tier_counts['Trung bình (Đa giao thức chuyển tiếp)']/16:.2f}%"],
        ["Thấp (Mã hóa / Sinh trắc)", str(tier_counts["Thấp (Chỉ truyền thông mã hóa / Sinh trắc)"]), f"{100*tier_counts['Thấp (Chỉ truyền thông mã hóa / Sinh trắc)']/16:.2f}%"],
    ]
    tt_shape = s11.shapes.add_table(4, 3, Inches(8.1), Inches(2.1), Inches(4.43), Inches(1.85))
    tt = tt_shape.table
    for r_i, row in enumerate(tier_tbl_rows):
        for c_i, val in enumerate(row):
            tt.cell(r_i, c_i).text = val
    style_table(tt, [2.43, 1.0, 1.0], NAVY, 10)

    add_bullets(s11, 8.1, 4.18, 4.43, 2.5, [
        ("Nghịch lý chuyển tiếp:", f"{osdp_with_legacy_panel}/12 đầu đọc có OSDP vẫn giữ Wiegand/Clock&Data và {osdp_with_125}/12 vẫn hỗ trợ 125 kHz."),
        ("Hệ quả an ninh:", "Nếu không tắt giao thức cũ khi triển khai, kẻ tấn công vẫn chọn con đường yếu nhất (Q2: clone 125 kHz hoặc Q5–Q6: BLE Key trên Wiegand)."),
        ("Ngoại lệ an toàn nhất:", "Chỉ HID Signo Biometric Reader 25B loại bỏ hoàn toàn 125 kHz & Wiegand."),
    ], font_size=11, space_after=6)

    # =========================================================================
    # SLIDE 12: ĐỀ XUẤT KIẾN TRÚC KẾT HỢP (HYBRID MODEL)
    # =========================================================================
    s12 = prs.slides.add_slide(blank)
    set_bg(s12)
    add_header(s12, "Phần 3 • Mô hình thuật toán kết hợp", "Kiến trúc Hybrid: Mô hình gốc (Fig. 24–25) + CIA Risk Scoring", 12)

    # 4 horizontal stages across the slide
    stages = [
        ("Tầng 1: Làm sạch dữ liệu", "Datasheet 6 hãng (Table 1)\n• Sửa lệch cột & thiếu sót\n• Tách mặc định vs tùy chọn\n• Vector đặc trưng 12 chiều", LIGHT_BLUE, BLUE),
        ("Tầng 2: Mô hình gốc", "Anatomy & Attacker Model\n• Air (Q1–Q4)\n• Panel (Q5–Q6)\n• Internal UI (Q7)", CARD_BG, NAVY),
        ("Tầng 3: Lượng hóa CIA", "CIA-Weighted Scoring\n• S_Air (0–4.5)\n• S_Panel (1.0–4.0)\n• S_UI (0–1.5) → Tổng 0–10", LIGHT_TEAL, TEAL),
        ("Tầng 4: Đánh giá & Mở rộng", "Xếp hạng & Hardening\n• Phân tầng Cao / TB / Thấp\n• Khuyến nghị tắt legacy\n• Sẵn sàng ML + SHAP", LIGHT_AMBER, AMBER),
    ]
    for idx, (st_title, st_body, st_bg, st_col) in enumerate(stages):
        lx = 0.55 + idx * 3.15
        add_card(s12, lx, 1.5, 2.85, 2.75, st_bg, st_col, 0.05)
        add_card_title(s12, lx + 0.15, 1.65, 2.55, st_title, st_col, 13)
        tb = s12.shapes.add_textbox(Inches(lx + 0.15), Inches(2.1), Inches(2.55), Inches(2.0))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = 0
        p = tf.paragraphs[0]
        p.text = st_body
        p.font.name = FONT
        p.font.size = Pt(11.5)
        p.font.color.rgb = DARK_TEXT
        p.line_spacing = 1.25
        if idx < 3:
            a = s12.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(lx + 2.9), Inches(2.7), Inches(0.2), Inches(0.32))
            a.fill.solid()
            a.fill.fore_color.rgb = NAVY
            a.line.fill.background()

    # Bottom Scoring Formula Card
    add_card(s12, 0.55, 4.5, 12.23, 2.35, WHITE, BORDER)
    add_card_title(s12, 0.8, 4.66, 11.7, "Quy tắc lượng hóa phơi nhiễm bề mặt tấn công (Deterministic Scoring từ CIA bài báo gốc)", NAVY, 14)
    add_bullets(s12, 0.8, 5.08, 11.7, 1.65, [
        ("S_Air (Tối đa 4,5 điểm):", "+3,0 nếu hỗ trợ 125 kHz hoặc Magnetic Stripe (không mã hóa); +1,0 nếu có BLE (ẩn chi tiết kỹ thuật / nguy cơ DoS); +0,5 nếu có Smart Contactless."),
        ("S_Panel (1,0–4,0 điểm):", "+4,0 nếu chỉ dùng Wiegand / Clock&Data (plaintext); +2,5 nếu dùng Wiegand/C&D song song OSDP/SSCP (rủi ro tương thích ngược); +1,0 nếu chỉ OSDP/SSCP (rủi ro Availability vật lý trên RS-485)."),
        ("S_UI (Tối đa 1,5 điểm):", "+1,0 nếu có Keypad (nguy cơ chế độ PIN-only / PIN bảo trì mặc định — Q7); +0,5 nếu có Text Display (rò rỉ trạng thái). Ngưỡng: Cao ≥ 6,5 | TB: 4,0–6,4 | Thấp < 4,0."),
    ], font_size=11.3, space_after=5)

    # =========================================================================
    # SLIDE 13: KẾT QUẢ ÁP DỤNG MÔ HÌNH KẾT HỢP & CASE STUDY
    # =========================================================================
    s13 = prs.slides.add_slide(blank)
    set_bg(s13)
    add_header(s13, "Phần 4 • Kết quả mô hình kết hợp", "Áp dụng mô hình kết hợp trên 16 đầu đọc & Case Study Wiegand vs OSDP", 13)

    # Left: Horizontal Bar Chart of top/representative exposure scores
    profiles_sorted = sorted(data["exposure_profiles"], key=lambda x: x["total"], reverse=True)
    # Pick 10 representative readers spanning all vendors and tiers
    rep_names = [
        "HID Signo 20K Reader",
        "HID iCLASS SE RMK40",
        "3millID 3MIL-R11325",
        "WaveLynx ET-25",
        "Allegion/Schlage MTKB15",
        "HID Mini Prox",
        "Farpointe Data P500",
        "Farpointe Data CSR-6.4L",
        "STid ARC16/BT Easyline",
        "HID Signo Biometric Reader 25B",
    ]
    prof_map = {p["reader"]: p for p in profiles_sorted}
    rep_profs = [prof_map[n] for n in rep_names]

    bar_data = CategoryChartData()
    bar_data.categories = [p["reader"].replace("Reader ", "") for p in rep_profs][::-1]
    bar_data.add_series("Điểm phơi nhiễm (0–10)", [p["total"] for p in rep_profs][::-1])

    c13 = s13.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.55), Inches(1.4), Inches(7.4), Inches(5.45), bar_data)
    ch13 = c13.chart
    ch13.has_legend = False
    ch13.value_axis.maximum_scale = 10.5
    ch13.value_axis.tick_labels.font.name = FONT
    ch13.value_axis.tick_labels.font.size = Pt(9.5)
    ch13.category_axis.tick_labels.font.name = FONT
    ch13.category_axis.tick_labels.font.size = Pt(9.5)
    pl13 = ch13.plots[0]
    pl13.has_data_labels = True
    pl13.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
    pl13.data_labels.number_format = "0.0"
    pl13.data_labels.font.name = FONT
    pl13.data_labels.font.size = Pt(9.5)
    pl13.series[0].format.fill.solid()
    pl13.series[0].format.fill.fore_color.rgb = BLUE

    # Right: Case study quantification
    cs = data["case_study"]
    w_case = cs["legacy_wiegand_125"]
    o_case = cs["hardened_osdp_sc"]
    reduction_pct = round(100.0 * (w_case["total"] - o_case["total"]) / w_case["total"], 1)

    add_card(s13, 8.15, 1.4, 4.63, 5.45, WHITE, BORDER)
    add_card_title(s13, 8.38, 1.58, 4.2, "Định lượng Case Study (tr. 19–20)", TEAL, 14.5)

    cs_tbl_rows = [
        ["Cấu hình triển khai", "Air", "Panel", "Tổng", "Mức"],
        ["Wiegand + 125 kHz", f"{w_case['air']}", f"{w_case['panel']}", f"{w_case['total']}", "Cao"],
        ["OSDP Secure + SC only", f"{o_case['air']}", f"{o_case['panel']}", f"{o_case['total']}", "Thấp"],
    ]
    cs_shape = s13.shapes.add_table(3, 5, Inches(8.38), Inches(2.05), Inches(4.18), Inches(1.45))
    cst = cs_shape.table
    for r_i, row in enumerate(cs_tbl_rows):
        for c_i, val in enumerate(row):
            cst.cell(r_i, c_i).text = val
    style_table(cst, [1.78, 0.55, 0.65, 0.6, 0.6], NAVY, 9.5)

    add_card(s13, 8.38, 3.7, 4.18, 0.95, LIGHT_TEAL, TEAL, 0.04)
    tb_red = s13.shapes.add_textbox(Inches(8.5), Inches(3.8), Inches(3.95), Inches(0.75))
    tf_red = tb_red.text_frame
    tf_red.word_wrap = True
    p_red = tf_red.paragraphs[0]
    p_red.text = f"Giảm {reduction_pct}% điểm phơi nhiễm ({w_case['total']} → {o_case['total']}/10) khi tắt 125 kHz và chuyển sang OSDP Secure Channel."
    p_red.font.name = FONT
    p_red.font.size = Pt(11)
    p_red.font.bold = True
    p_red.font.color.rgb = NAVY

    add_bullets(s13, 8.38, 4.82, 4.18, 1.85, [
        ("So với bài báo gốc:", "Bài báo chỉ nhận xét định tính 'giảm rủi ro C & I'; mô hình kết hợp lượng hóa rõ từng lớp giao diện."),
        ("Khuyến nghị thực tế:", "Mua đầu đọc đa công nghệ (Signo 20K, ET-25) nhưng phải vô hiệu hóa 125 kHz & Wiegand khi vận hành."),
    ], font_size=11, space_after=6)

    # =========================================================================
    # SLIDE 14: KẾT QUẢ ĐẠT ĐƯỢC, HẠN CHẾ & HƯỚNG PHÁT TRIỂN
    # =========================================================================
    s14 = prs.slides.add_slide(blank)
    set_bg(s14)
    add_header(s14, "Phần 4 • Tổng kết", "Kết quả đạt được, Hạn chế còn tồn tại & Hướng phát triển", 14)

    cols_s14 = [
        ("Kết quả đạt được", TEAL, [
            ("Cập nhật & tái lập 100% số liệu thật:", "Trích xuất và tính toán lại chính xác dữ liệu 16 đầu đọc từ 6 hãng trong Table 1 (2026)."),
            ("Làm sạch dữ liệu minh bạch:", "Phát hiện và hiệu chỉnh 5 sai lệch giữa Table 1 và mô tả datasheet (R10, RKLB40, Signo 20K, ET-10, ET-25)."),
            ("Đề xuất mô hình kết hợp (Hybrid):", "Lượng hóa mô hình Fig. 24–25 bằng điểm phơi nhiễm CIA (0–10), làm rõ rủi ro tương thích ngược."),
        ]),
        ("Hạn chế còn tồn tại", AMBER, [
            ("Chưa có dữ liệu kiểm thử thực tế:", "Bài báo gốc là Review Article, không công bố tập log hay kết quả tấn công live để huấn luyện ML."),
            ("Thông số nội bộ bị đóng kín:", "Chi tiết giao thức của 5 giải pháp Mobile, HID SEOS và SSCP không được hãng công khai."),
            ("Trọng số đề xuất mang tính cấu trúc:", "Thang điểm 0–10 phản ánh bề mặt giao diện từ tài liệu, cần hiệu chuẩn thêm bằng dữ liệu CVE/thực nghiệm."),
        ]),
        ("Hướng phát triển tiếp theo", BLUE, [
            ("Thực nghiệm phần cứng & giao thức:", "Thu thập dữ liệu kiểm thử thực tế trên Proxmark3, bus RS-485 OSDP/SSCP và BLE (DoS / relay attack)."),
            ("Xây dựng bộ dữ liệu có nhãn:", "Kết hợp cấu hình đầu đọc + lịch sử lỗ hổng NVD/CVE để tạo tập dữ liệu huấn luyện chuẩn hóa."),
            ("Tích hợp ML & SHAP:", "Huấn luyện mô hình phân loại rủi ro (như CatBoost/XGBoost) và dùng SHAP giải thích mức đóng góp từng giao diện."),
        ]),
    ]
    for idx, (ctitle, ccol, citems) in enumerate(cols_s14):
        lx = 0.55 + idx * 4.15
        add_card(s14, lx, 1.45, 3.93, 5.4, WHITE, ccol)
        add_card_title(s14, lx + 0.2, 1.65, 3.55, ctitle, ccol, 15)
        add_bullets(s14, lx + 0.2, 2.15, 3.55, 4.5, citems, font_size=11.5, space_after=10)

    # =========================================================================
    # SLIDE 15: CẢM ƠN
    # =========================================================================
    s15 = prs.slides.add_slide(blank)
    set_bg(s15, NAVY)

    strip15 = s15.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.32), Inches(7.5))
    strip15.fill.solid()
    strip15.fill.fore_color.rgb = TEAL
    strip15.line.fill.background()

    ct15 = s15.shapes.add_textbox(Inches(1.0), Inches(2.35), Inches(11.3), Inches(1.5))
    tf15 = ct15.text_frame
    tf15.word_wrap = True
    p15 = tf15.paragraphs[0]
    p15.text = "CẢM ƠN THẦY VÀ CÁC BẠN\nĐÃ LẮNG NGHE!"
    p15.font.name = FONT
    p15.font.size = Pt(40)
    p15.font.bold = True
    p15.font.color.rgb = WHITE
    p15.alignment = PP_ALIGN.CENTER

    sub15 = s15.shapes.add_textbox(Inches(1.5), Inches(4.35), Inches(10.3), Inches(1.4))
    stf15 = sub15.text_frame
    stf15.word_wrap = True
    sp15 = stf15.paragraphs[0]
    sp15.text = "Rất mong nhận được ý kiến đóng góp của Thầy và các bạn."
    sp15.font.name = FONT
    sp15.font.size = Pt(18)
    sp15.font.color.rgb = RGBColor(94, 234, 212)
    sp15.alignment = PP_ALIGN.CENTER
    sp15.space_after = Pt(14)

    sp15_2 = stf15.add_paragraph()
    sp15_2.text = "Tài liệu tham khảo chính: Peter Jones, Lowri Williams, Eirini Anthi (2026), 'The anatomy of an access control reader: a cybersecurity perspective', Journal of Cybersecurity, 12(1), 1–22."
    sp15_2.font.name = FONT
    sp15_2.font.size = Pt(11.5)
    sp15_2.font.color.rgb = RGBColor(148, 163, 184)
    sp15_2.alignment = PP_ALIGN.CENTER

    docs_dir = root / "docs"
    docs_dir.mkdir(parents=True, exist_ok=True)
    out_pptx = docs_dir / "BaoCao_CuoiKy_AccessControlReader_2026.pptx"
    prs.save(str(out_pptx))
    print(f"Generated {out_pptx} with {len(prs.slides)} slides.")


if __name__ == "__main__":
    main()
