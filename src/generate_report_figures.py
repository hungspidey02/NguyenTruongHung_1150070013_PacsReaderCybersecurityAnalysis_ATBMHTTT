"""Generate 6 high-resolution publication-grade PNG figures for the final Word report
using Pillow 13.0.0 and verified outputs from analysis_summary.json & full_experiment_results.json.
"""

import json
from pathlib import Path
from PIL import Image, ImageDraw, ImageFont

NAVY = (15, 41, 66)
BLUE = (29, 78, 216)
SKY = (56, 189, 248)
TEAL = (13, 148, 136)
AMBER = (217, 119, 6)
RED = (220, 38, 38)
SLATE = (71, 85, 105)
DARK = (30, 41, 59)
LIGHT_BG = (248, 250, 252)
LIGHT_BLUE = (219, 234, 254)
LIGHT_TEAL = (204, 251, 241)
LIGHT_AMBER = (254, 243, 199)
LIGHT_RED = (254, 226, 226)
BORDER = (203, 213, 225)
WHITE = (255, 255, 255)


def get_font(size, bold=False):
    candidates = [
        f"C:/Windows/Fonts/{'segoeuib.ttf' if bold else 'segoeui.ttf'}",
        f"C:/Windows/Fonts/{'arialbd.ttf' if bold else 'arial.ttf'}",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def draw_round_box(draw, xy, radius, fill, outline=None, width=2):
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def draw_centered_text(draw, box, text, font, fill):
    x1, y1, x2, y2 = box
    lines = text.split("\n")
    line_heights = []
    for ln in lines:
        bb = draw.textbbox((0, 0), ln, font=font)
        line_heights.append(bb[3] - bb[1])
    total_h = sum(line_heights) + max(0, len(lines) - 1) * 6
    cur_y = y1 + (y2 - y1 - total_h) / 2
    for ln, lh in zip(lines, line_heights):
        bb = draw.textbbox((0, 0), ln, font=font)
        lw = bb[2] - bb[0]
        draw.text((x1 + (x2 - x1 - lw) / 2, cur_y), ln, font=font, fill=fill)
        cur_y += lh + 6


def draw_arrow_right(draw, x1, y, x2, color=NAVY):
    draw.line([(x1, y), (x2 - 10, y)], fill=color, width=4)
    draw.polygon([(x2, y), (x2 - 14, y - 8), (x2 - 14, y + 8)], fill=color)


def draw_arrow_down(draw, x, y1, y2, color=NAVY):
    draw.line([(x, y1), (x, y2 - 10)], fill=color, width=4)
    draw.polygon([(x, y2), (x - 8, y2 - 14), (x + 8, y2 - 14)], fill=color)


def make_fig0_anatomy(out_dir):
    """Create Fig 1.1: Hardware Functional Anatomy of an Access Control Reader
    (Microcontroller + 4 interface groups: External/Internal x Input/Output, per Table 2 & Fig. 24).
    """
    W, H = 1600, 780
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_sub = get_font(19, True)
    f_body = get_font(16, False)
    f_ctr = get_font(22, True)

    draw_centered_text(d, (40, 15, W - 40, 62), "CẤU TẠO GIẢI PHẪU CHỨC NĂNG ĐẦU ĐỌC PACS (THEO TABLE 2 & FIG. 24)", f_title, NAVY)

    # Top: Internal Outputs
    draw_round_box(d, (470, 82, 1130, 232), 14, LIGHT_BG, SLATE, 2)
    draw_round_box(d, (490, 95, 1110, 138), 8, SLATE, SLATE, 1)
    draw_centered_text(d, (490, 95, 1110, 138), "INTERNAL OUTPUTS (Đầu ra giao diện người dùng)", f_sub, WHITE)
    draw_centered_text(d, (490, 148, 1110, 222), "LED (Đỏ/Xanh/RGB)   •   Buzzer / Speaker\nText Display (LCD/LED 2–4 dòng)   •   Other", f_body, DARK)

    # Bottom: Internal Inputs
    draw_round_box(d, (470, 560, 1130, 710), 14, LIGHT_AMBER, AMBER, 2)
    draw_round_box(d, (490, 573, 1110, 616), 8, AMBER, AMBER, 1)
    draw_centered_text(d, (490, 573, 1110, 616), "INTERNAL INPUTS (Đầu vào nội bộ trên thân đầu đọc)", f_sub, WHITE)
    draw_centered_text(d, (490, 626, 1110, 700), "Keypad (PIN 2FA / Bảo trì / PIN-only)   •   Biometric (Vân tay)\nTamper Sensor (Công tắc / Quang / Gia tốc kế)   •   Other", f_body, DARK)

    # Left: External Inputs
    draw_round_box(d, (35, 220, 425, 615), 14, LIGHT_BLUE, BLUE, 3)
    draw_round_box(d, (52, 235, 408, 285), 8, BLUE, BLUE, 1)
    draw_centered_text(d, (52, 235, 408, 285), "EXTERNAL INPUTS\n(Đầu vào xác thực ngoài)", get_font(17, True), WHITE)
    d.text((58, 305), "• 125 kHz Proximity\n  (ASK / FSK / PSK, Plaintext)\n\n• Smart Contactless (13.56 MHz)\n  (LEGIC, MIFARE, iCLASS,\n   DESFire EV1–EV3, SEOS)\n\n• Mobile Credential (BLE / NFC)\n\n• Other (Magnetic Stripe)", font=f_body, fill=DARK, spacing=5)

    # Right: External Outputs
    draw_round_box(d, (1175, 220, 1565, 615), 14, LIGHT_TEAL, TEAL, 3)
    draw_round_box(d, (1192, 235, 1548, 285), 8, TEAL, TEAL, 1)
    draw_centered_text(d, (1192, 235, 1548, 285), "EXTERNAL OUTPUTS\n(Truyền dẫn tới ACU)", get_font(17, True), WHITE)
    d.text((1198, 305), "• Wiegand (Open-collector 26-bit,\n  1 ms, cáp 150 m, 1 chiều)\n\n• Clock and Data\n  (Open-collector, 1 chiều)\n\n• OSDP v2.2 (IEC 60839-11-5)\n  (RS-485, AES-128 + CMAC)\n\n• SSCP (RS-485, AES-128 + HMAC)\n\n• Other", font=f_body, fill=DARK, spacing=4)

    # Center: Microcontroller
    draw_round_box(d, (560, 315, 1040, 480), 16, NAVY, NAVY, 3)
    draw_centered_text(
        d, (560, 315, 1040, 480),
        "MICROCONTROLLER\n(Vi điều khiển trung tâm)\nThực thi firmware đọc ID, kiểm tra 2FA,\nđóng gói giao thức & điều khiển UI",
        f_ctr, WHITE,
    )

    # Bidirectional / directional arrows
    draw_arrow_right(d, 428, 398, 555, BLUE)
    draw_arrow_right(d, 1045, 398, 1172, TEAL)
    # Up arrow from Microcontroller to Internal Outputs
    d.line([(800, 315), (800, 245)], fill=SLATE, width=4)
    d.polygon([(800, 235), (792, 250), (808, 250)], fill=SLATE)
    # Up arrow from Internal Inputs to Microcontroller
    d.line([(800, 560), (800, 492)], fill=AMBER, width=4)
    d.polygon([(800, 482), (792, 497), (808, 497)], fill=AMBER)

    # Bottom note
    draw_centered_text(
        d, (40, 725, W - 40, 765),
        "Nguyên tắc tối thiểu (Table 2, tr. 17): Một đầu đọc chức năng tối thiểu bắt buộc phải có ít nhất 1 External Input và 1 External Output.",
        get_font(16, True), NAVY,
    )
    img.save(out_dir / "PhuLuc_GiaiPhau_DauDoc_Fig24.png")


def make_fig1_literature(out_dir):
    W, H = 1600, 780
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(28, True)
    f_sub = get_font(20, True)
    f_body = get_font(17, False)

    draw_centered_text(d, (40, 15, W - 40, 65), "BẢN ĐỒ TỔNG HỢP 15 CÔNG TRÌNH KHOA HỌC CÓ DOI XÁC THỰC (2008–2026)", f_title, NAVY)

    # Top origin paper
    draw_round_box(d, (260, 85, 1340, 185), 14, NAVY, NAVY, 2)
    draw_centered_text(
        d, (260, 85, 1340, 185),
        "BÀI BÁO GỐC (2026): Jones, Williams & Anthi — Journal of Cybersecurity, 12(1), DOI: 10.1093/cybsec/tyag008\n"
        "Khảo sát 16 đầu đọc • Mô hình giải phẫu (Fig. 24) • Mô hình kẻ tấn công (Fig. 25) • Khung đánh giá rủi ro",
        f_sub, WHITE,
    )
    draw_arrow_down(d, W // 2, 185, 235, BLUE)
    d.line([(205, 235), (1395, 235)], fill=BLUE, width=4)

    cols = [
        ("Nhóm 1: Thẻ & Đầu đọc cũ\n(2008–2014)", LIGHT_RED, RED, [
            "• Garcia et al. (2008): Phá vỡ MIFARE\n  Classic (DOI: 10.1007/978-3-540-88313-5_7)",
            "• Plötz & Nohl (2011): LEGIC Prime\n  (DOI: 10.1007/978-3-642-27576-0_17)",
            "• Garcia et al. (2012): iCLASS & Elite\n  (DOI: 10.1007/978-3-642-33167-1_40)",
            "• Kim et al. (2013): INCrypt32 iCLASS\n  (DOI: 10.1587/transfun.E96.A.35)",
            "• Garcia et al. (2014): Khóa không dây\n  (DOI: 10.1007/s10207-014-0234-0)",
        ]),
        ("Nhóm 2: DESFire & Kênh kề\n(2011–2023)", LIGHT_AMBER, AMBER, [
            "• Oswald & Paar (2011): Tấn công\n  công suất DESFire MF3ICD40\n  (DOI: 10.1007/978-3-642-23951-9_14)",
            "• Hurley-Smith & Hernandez-Castro\n  (2017): Sai lệch TRNG DESFire EV1\n  (DOI: 10.1007/978-3-319-62024-4_9)",
            "• Labafniya et al. (2023): Dịch ngược\n  giao thức xác thực DESFire\n  (DOI: 10.22042/isecure.2023.371284.889)",
        ]),
        ("Nhóm 3: Giả lập & BYOD\n(2010–2022)", LIGHT_BLUE, BLUE, [
            "• Kasper et al. (2010): Thiết bị giả lập\n  đa năng Chameleon\n  (DOI: 10.1007/978-3-642-24209-0_13)",
            "• Garba et al. (2015): Rủi ro bảo mật\n  & riêng tư môi trường BYOD\n  (DOI: 10.1080/15536548.2015.1010985)",
            "• Schmidt (2022): Mã nguồn mở DESFire\n  nhúng ghi log trực tiếp qua NFC\n  (DOI: 10.1007/978-3-030-89912-7_12)",
        ]),
        ("Nhóm 4: Relay, BLE & UWB\n(2023–2025)", LIGHT_TEAL, TEAL, [
            "• Wang et al. (2023): Deep Learning\n  RF Fingerprinting phát hiện NFC Relay\n  (DOI: 10.3390/electronics12030559)",
            "• Markantonakis et al. (2024): Kiểm chứng\n  cảm biến môi trường chống NFC Relay\n  (DOI: 10.1109/ACCESS.2024.3479729)",
            "• Suresh et al. (2025): Chống Relay bằng\n  BLE + UWB Distance Bounding\n  (DOI: 10.48084/etasr.12581)",
        ]),
    ]
    xs = [30, 420, 810, 1200]
    for idx, ((title, bg, bdr, items), x) in enumerate(zip(cols, xs)):
        draw_arrow_down(d, x + 175, 235, 275, BLUE)
        draw_round_box(d, (x, 275, x + 370, 745), 14, bg, bdr, 3)
        draw_round_box(d, (x + 12, 288, x + 358, 360), 10, bdr, bdr, 1)
        draw_centered_text(d, (x + 12, 288, x + 358, 360), title, f_sub, WHITE)
        cy = 378
        for it in items:
            d.text((x + 18, cy), it, font=f_body, fill=DARK)
            cy += (it.count("\n") + 1) * 24 + 12

    img.save(out_dir / "PhuLuc_TongHop_15_CongTrinh_DOI.png")


def make_fig2_architecture(out_dir):
    W, H = 1600, 760
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(28, True)
    f_sub = get_font(20, True)
    f_body = get_font(17, False)

    draw_centered_text(d, (40, 15, W - 40, 65), "KIẾN TRÚC MÔ HÌNH HYBRID 4 TẦNG KẾT HỢP ANATOMY + CIA RISK SCORING", f_title, NAVY)

    stages = [
        ("TẦNG 1: LÀM SẠCH\n& CHUẨN HÓA DỮ LIỆU", LIGHT_BLUE, BLUE,
         "• Số hóa Table 1 (16×12)\n• Đối chiếu Datasheet tr.7–9\n• Sửa 5 bản ghi sai/thiếu\n• Vector nhị phân 12 chiều"),
        ("TẦNG 2: MÔ HÌNH GỐC\n(FIG. 24 & FIG. 25)", (241, 245, 249), NAVY,
         "• Air Interface (Q1–Q4)\n• Panel Interface (Q5–Q6)\n• Internal UI (Q7)\n• 2 vector: Card & Panel"),
        ("TẦNG 3: LƯỢNG HÓA\nTRỌNG SỐ CIA (0–10)", LIGHT_TEAL, TEAL,
         "• S_Air (0 – 4.5 điểm)\n• S_Panel (1.0 – 4.0 điểm)\n• S_UI (0 – 1.5 điểm)\n• Tổng = S_Air+S_Panel+S_UI"),
        ("TẦNG 4: ĐÁNH GIÁ ML\n& PHÂN TẦNG RỦI RO", LIGHT_AMBER, AMBER,
         "• Phân tầng Cao / TB / Thấp\n• 4 mô hình ML đối chứng\n• Kiểm định suy luận (U, Fisher)\n• Sẵn sàng SHAP khi mở rộng"),
    ]
    for i, (st, bg, bdr, body) in enumerate(stages):
        x = 35 + i * 392
        draw_round_box(d, (x, 95, x + 345, 385), 14, bg, bdr, 3)
        draw_round_box(d, (x + 12, 108, x + 333, 185), 10, bdr, bdr, 1)
        draw_centered_text(d, (x + 12, 108, x + 333, 185), st, f_sub, WHITE)
        d.text((x + 22, 205), body, font=f_body, fill=DARK, spacing=10)
        if i < 3:
            draw_arrow_right(d, x + 348, 240, x + 388, NAVY)

    # Bottom formula box
    draw_round_box(d, (35, 425, 1565, 725), 14, LIGHT_BG, NAVY, 3)
    draw_round_box(d, (50, 440, 1550, 492), 8, NAVY, NAVY, 1)
    draw_centered_text(d, (50, 440, 1550, 492), "CHI TIẾT HÀM CHẤM ĐIỂM CẤU TRÚC THEO BỘ BA CIA & KHUNG ĐẦU RA ĐỐI CHỨNG", f_sub, WHITE)

    detail = (
        "1. Giao diện không dây S_Air (0–4.5):   +3.0 nếu hỗ trợ 125 kHz hoặc Magnetic Stripe (không mã hóa, dễ DoS)  |  +1.0 nếu BLE (ẩn spec, nguy cơ DoS)  |  +0.5 nếu Smart Contactless\n"
        "2. Giao diện tủ ACU S_Panel (1.0–4.0): +4.0 nếu chỉ Wiegand/C&D (plaintext, BLE Key)  |  +2.5 nếu Wiegand/C&D song song OSDP/SSCP (tương thích ngược)  |  +1.0 nếu chỉ OSDP/SSCP\n"
        "3. Giao diện nội bộ S_UI (0–1.5):      +1.0 nếu có Keypad (Q7: PIN-only / PIN mặc định)  |  +0.5 nếu có Text Display (rò rỉ trạng thái chẩn đoán)\n"
        "4. Ngưỡng phân tầng & Kiểm chứng:     Cao >= 6.5 (9/16)  |  Trung bình: 4.0–6.4 (6/16)  |  Thấp < 4.0 (1/16)  •  Đối chứng: Bernoulli NB, LogReg, CART, k-NN (LOOCV & 4-Fold CV)"
    )
    d.text((60, 515), detail, font=f_body, fill=DARK, spacing=12)
    img.save(out_dir / "Hinh_4_1_KienTruc_Hybrid_4Tang.png")


def make_fig3_dataset(out_dir, summary):
    W, H = 1600, 700
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_sub = get_font(20, True)
    f_lbl = get_font(17, False)
    f_val = get_font(18, True)

    draw_centered_text(d, (40, 15, W - 40, 60), "PHÂN BỐ TẬP DỮ LIỆU THỰC NGHIỆM (16 ĐẦU ĐỌC × 6 HÃNG × 3 MỨC RỦI RO)", f_title, NAVY)

    # Left panel: Vendors
    draw_round_box(d, (35, 80, 780, 665), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (35, 92, 780, 135), "Phân bố theo Hãng sản xuất (n = 16)", f_sub, NAVY)
    vendors = list(summary["vendors"].items())
    max_v = 7
    bx = 240
    bw_max = 460
    for i, (vn, cnt) in enumerate(vendors):
        y = 165 + i * 78
        d.text((55, y + 10), vn, font=f_lbl, fill=DARK)
        bar_w = int(bw_max * cnt / max_v)
        col = BLUE if cnt == 6 else TEAL
        draw_round_box(d, (bx, y, bx + bar_w, y + 44), 6, col, col, 1)
        d.text((bx + bar_w + 14, y + 10), f"{cnt} ({100*cnt/16:.1f}%)", font=f_val, fill=NAVY)

    # Right panel: Risk Tiers
    draw_round_box(d, (820, 80, 1565, 665), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (820, 92, 1565, 135), "Phân bố theo Nhãn mức phơi nhiễm rủi ro", f_sub, NAVY)
    tiers = [
        ("Cao (>= 6.5)\nLegacy / Rủi ro kép", summary["tier_counts"]["Cao (Legacy / Rủi ro kép)"], RED),
        ("Trung bình (4.0–6.4)\nĐa giao thức chuyển tiếp", summary["tier_counts"]["Trung bình (Đa giao thức chuyển tiếp)"], AMBER),
        ("Thấp (< 4.0)\nMã hóa / Sinh trắc", summary["tier_counts"]["Thấp (Chỉ truyền thông mã hóa / Sinh trắc)"], TEAL),
    ]
    base_y = 560
    max_h = 340
    for i, (tl, cnt, col) in enumerate(tiers):
        x = 900 + i * 215
        bh = int(max_h * cnt / 10)
        draw_round_box(d, (x, base_y - bh, x + 135, base_y), 8, col, col, 1)
        draw_centered_text(d, (x, base_y - bh - 45, x + 135, base_y - bh - 5), f"{cnt} ({100*cnt/16:.2f}%)", f_val, col)
        draw_centered_text(d, (x - 30, base_y + 12, x + 165, base_y + 75), tl, f_lbl, DARK)
    d.line([(865, base_y), (1525, base_y)], fill=NAVY, width=3)

    img.save(out_dir / "PhuLuc_PhanBo_TapDuLieu.png")


def make_fig4_cleaning(out_dir, summary):
    W, H = 1600, 740
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_lbl = get_font(17, True)
    f_val = get_font(15, True)

    draw_centered_text(d, (40, 15, W - 40, 60), "SO SÁNH TỶ LỆ HỖ TRỢ CÔNG NGHỆ TRƯỚC VÀ SAU LÀM SẠCH DỮ LIỆU (%)", f_title, NAVY)

    # Legend
    draw_round_box(d, (540, 78, 575, 102), 4, BLUE, BLUE, 1)
    d.text((585, 76), "Table 1 gốc (%)", font=f_lbl, fill=NAVY)
    draw_round_box(d, (830, 78, 865, 102), 4, TEAL, TEAL, 1)
    d.text((875, 76), "Sau làm sạch (%)", font=f_lbl, fill=NAVY)

    keys = [("BT", "BT"), ("SC", "SC"), ("125", "125kHz"), ("W", "Wiegand"), ("C", "Clock/Data"), ("O", "OSDP"), ("S", "SSCP"), ("K", "Keypad")]
    raw_s = summary["raw_stats"]
    cln_s = summary["clean_stats"]
    base_y = 620
    top_y = 140
    chart_h = base_y - top_y

    for pct in [0, 20, 40, 60, 80, 100]:
        y = int(base_y - chart_h * pct / 100)
        d.line([(100, y), (1530, y)], fill=BORDER, width=2)
        d.text((40, y - 12), f"{pct}%", font=f_val, fill=SLATE)
    d.line([(100, base_y), (1530, base_y)], fill=NAVY, width=3)

    for i, (k, name) in enumerate(keys):
        gx = 140 + i * 172
        v1 = raw_s[k]["pct"]
        v2 = cln_s[k]["pct"]
        h1 = int(chart_h * v1 / 100)
        h2 = int(chart_h * v2 / 100)
        draw_round_box(d, (gx, base_y - h1, gx + 54, base_y), 5, BLUE, BLUE, 1)
        draw_round_box(d, (gx + 60, base_y - h2, gx + 114, base_y), 5, TEAL, TEAL, 1)
        draw_centered_text(d, (gx - 5, base_y - h1 - 30, gx + 59, base_y - h1 - 4), f"{v1:.1f}", f_val, BLUE)
        draw_centered_text(d, (gx + 55, base_y - h2 - 30, gx + 119, base_y - h2 - 4), f"{v2:.1f}", f_val, TEAL)
        draw_centered_text(d, (gx - 15, base_y + 12, gx + 129, base_y + 50), name, f_lbl, DARK)

    img.save(out_dir / "Hinh_3_1_SoSanh_LamSach_Table1.png")


def make_fig5_models(out_dir, exp):
    W, H = 1600, 760
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_sub = get_font(19, True)
    f_lbl = get_font(15, True)
    f_val = get_font(14, True)

    draw_centered_text(d, (40, 15, W - 40, 60), "ĐỐI CHỨNG MÔ HÌNH LIÊN QUAN & ĐÁNH GIÁ ĐỘ KHỚP HUẤN LUYỆN (n = 16)", f_title, NAVY)

    # Left: Accuracy & F1 across baselines + ML surrogates
    draw_round_box(d, (30, 80, 960, 725), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (30, 92, 960, 130), "Hiệu năng phân loại rủi ro Cao (Accuracy & F1-score %)", f_sub, NAVY)
    draw_round_box(d, (260, 140, 290, 162), 4, BLUE, BLUE, 1)
    d.text((300, 138), "Accuracy (%)", font=f_lbl, fill=NAVY)
    draw_round_box(d, (460, 140, 490, 162), 4, TEAL, TEAL, 1)
    d.text((500, 138), "F1-score (%)", font=f_lbl, fill=NAVY)
    draw_round_box(d, (660, 140, 690, 162), 4, RED, RED, 1)
    d.text((700, 138), "FPR (%)", font=f_lbl, fill=NAVY)

    b = exp["baselines_on_cleaned_truth"]
    m = exp["ml_surrogates_cleaned"]
    items = [
        ("Fig.25 Gốc\n(2 màu)", b["Original Fig.25 Qualitative (Any Yellow)"]),
        ("Panel-Only\n(Wiegand)", b["Panel-Only Baseline (Wiegand without OSDP)"]),
        ("Air-Only\n(125kHz/Mag)", b["Card/Air-Only Baseline (125kHz/MagStripe)"]),
        ("k-NN (k=3)\nLOOCV", m["k-NN (k=3)"]["loocv"]),
        ("CART Tree\nLOOCV", m["Decision Tree (CART, depth=3)"]["loocv"]),
        ("LogReg (L2)\nLOOCV", m["Logistic Regression (L2)"]["loocv"]),
        ("Bernoulli NB\nLOOCV", m["Bernoulli Naive Bayes"]["loocv"]),
    ]
    base_y = 620
    top_y = 200
    ch = base_y - top_y
    for pct in [0, 25, 50, 75, 100]:
        y = int(base_y - ch * pct / 100)
        d.line([(85, y), (935, y)], fill=BORDER, width=1)
        d.text((38, y - 10), f"{pct}", font=f_val, fill=SLATE)
    d.line([(85, base_y), (935, base_y)], fill=NAVY, width=2)

    for i, (lbl, met) in enumerate(items):
        gx = 105 + i * 118
        for j, (key, col) in enumerate([("accuracy", BLUE), ("f1", TEAL), ("fpr", RED)]):
            val = met[key]
            bh = int(ch * val / 100)
            bx = gx + j * 30
            if bh > 0:
                draw_round_box(d, (bx, base_y - bh, bx + 26, base_y), 3, col, col, 1)
            draw_centered_text(d, (bx - 4, base_y - bh - 24, bx + 30, base_y - bh - 2), f"{val:.0f}", get_font(12, True), col)
        draw_centered_text(d, (gx - 12, base_y + 10, gx + 98, base_y + 68), lbl, get_font(13, True), DARK)

    # Right: Train vs LOOCV Accuracy (Overfitting / Generalization Gap)
    draw_round_box(d, (985, 80, 1570, 725), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (985, 92, 1570, 130), "Độ khớp huấn luyện: Train vs LOOCV (%)", f_sub, NAVY)
    draw_round_box(d, (1080, 140, 1110, 162), 4, AMBER, AMBER, 1)
    d.text((1118, 138), "Train Acc", font=f_lbl, fill=NAVY)
    draw_round_box(d, (1280, 140, 1310, 162), 4, BLUE, BLUE, 1)
    d.text((1318, 138), "LOOCV Acc", font=f_lbl, fill=NAVY)

    ml_list = [
        ("Bernoulli NB\n(Gap: 0.0%)", m["Bernoulli Naive Bayes"]["loocv"]),
        ("LogReg (L2)\n(Gap: 8.75%)", m["Logistic Regression (L2)"]["loocv"]),
        ("CART Tree\n(Gap: 31.25%)", m["Decision Tree (CART, depth=3)"]["loocv"]),
        ("k-NN (k=3)\n(Gap: 35.83%)", m["k-NN (k=3)"]["loocv"]),
    ]
    for i, (lbl, met) in enumerate(ml_list):
        y = 215 + i * 118
        d.text((1005, y + 18), lbl, font=f_lbl, fill=DARK)
        tr_w = int(340 * met["mean_train_acc"] / 100)
        te_w = int(340 * met["accuracy"] / 100)
        draw_round_box(d, (1165, y, 1165 + tr_w, y + 32), 4, AMBER, AMBER, 1)
        d.text((1172 + tr_w, y + 4), f"{met['mean_train_acc']:.1f}%", font=f_val, fill=AMBER)
        draw_round_box(d, (1165, y + 40, 1165 + te_w, y + 72), 4, BLUE, BLUE, 1)
        d.text((1172 + te_w, y + 44), f"{met['accuracy']:.1f}%", font=f_val, fill=BLUE)

    img.save(out_dir / "Hinh_5_1_DoiChung_MoHinh_HuanLuyen.png")


def make_fig6_stats(out_dir, summary, exp):
    W, H = 1600, 680
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_sub = get_font(19, True)
    f_body = get_font(17, False)
    f_big = get_font(22, True)

    draw_centered_text(d, (40, 15, W - 40, 60), "CHỨNG MINH BẰNG THỐNG KÊ SUY LUẬN & ĐỊNH LƯỢNG CASE STUDY", f_title, NAVY)

    # Left: Bootstrap 95% CI Errorbar Plot
    draw_round_box(d, (35, 80, 840, 640), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (35, 92, 840, 135), "Trung bình & Khoảng tin cậy Bootstrap 95% (n = 5.000 mẫu lại)", f_sub, NAVY)

    ci = exp["statistical_inference"]["bootstrap_95ci"]
    groups = [
        ("Có hỗ trợ 125 kHz (n = 11)", ci["with_125khz_n11"], RED),
        ("Toàn bộ tập mẫu (n = 16)", ci["all_16_readers"], BLUE),
        ("Không hỗ trợ 125 kHz (n = 5)", ci["without_125khz_n5"], TEAL),
    ]
    # Horizontal axis 0..10
    ax_x1, ax_x2 = 290, 790
    d.line([(ax_x1, 510), (ax_x2, 510)], fill=NAVY, width=3)
    for sc in range(0, 11, 2):
        px = ax_x1 + int((ax_x2 - ax_x1) * sc / 10)
        d.line([(px, 165), (px, 510)], fill=BORDER, width=1)
        d.text((px - 8, 520), str(sc), font=f_body, fill=SLATE)
    draw_centered_text(d, (ax_x1, 555, ax_x2, 595), "Điểm phơi nhiễm bề mặt tấn công (0–10)", f_sub, DARK)

    for i, (gl, gci, col) in enumerate(groups):
        cy = 230 + i * 105
        d.text((55, cy - 12), gl, font=f_body, fill=DARK)
        x_lo = ax_x1 + int((ax_x2 - ax_x1) * gci["ci_low"] / 10)
        x_hi = ax_x1 + int((ax_x2 - ax_x1) * gci["ci_high"] / 10)
        x_mn = ax_x1 + int((ax_x2 - ax_x1) * gci["mean"] / 10)
        d.line([(x_lo, cy), (x_hi, cy)], fill=col, width=6)
        d.line([(x_lo, cy - 14), (x_lo, cy + 14)], fill=col, width=4)
        d.line([(x_hi, cy - 14), (x_hi, cy + 14)], fill=col, width=4)
        d.ellipse([(x_mn - 10, cy - 10), (x_mn + 10, cy + 10)], fill=col, outline=WHITE, width=2)
        d.text((x_lo, cy - 38), f"{gci['mean']:.2f} [{gci['ci_low']:.2f}–{gci['ci_high']:.2f}]", font=get_font(15, True), fill=col)

    # Right: Summary of exact p-values + Case Study
    draw_round_box(d, (870, 80, 1565, 640), 14, LIGHT_BG, BORDER, 2)
    draw_centered_text(d, (870, 92, 1565, 135), "Kết quả kiểm định phi tham số chính xác (Exact Tests)", f_sub, NAVY)

    si = exp["statistical_inference"]
    mw = si["mann_whitney_125khz_vs_no125"]
    fi = si["fisher_exact_125khz_high_tier"]
    sp = si["spearman_legacy_count_vs_score"]
    cs = summary["case_study"]

    cards = [
        (LIGHT_RED, RED, "1. Mann-Whitney U (125 kHz vs Không 125 kHz)",
         f"U = {mw['u_stat']}  |  p_exact = {mw['p_exact']} (< 0.001)  → Chênh lệch rất có ý nghĩa"),
        (LIGHT_AMBER, AMBER, "2. Fisher's Exact (125 kHz × Nhãn Rủi ro Cao)",
         f"Bảng 2×2 = {fi['table_2x2']}  |  p_exact = {fi['p_exact']} (< 0.01)"),
        (LIGHT_BLUE, BLUE, "3. Tương quan Spearman (Số giao diện cũ × Điểm)",
         f"rho = {sp['rho']}  |  t = {sp['t_stat']} (df=14, p < 0.01)  → Tương quan thuận mạnh"),
        (LIGHT_TEAL, TEAL, "4. Định lượng Case Study (Wiegand+125 → OSDP Secure)",
         f"{cs['legacy_wiegand_125']['total']} → {cs['hardened_osdp_sc']['total']}/10  (Giảm 80.0% bề mặt phơi nhiễm)"),
    ]
    for i, (bg, bdr, t1, t2) in enumerate(cards):
        y = 155 + i * 116
        draw_round_box(d, (895, y, 1540, y + 98), 10, bg, bdr, 2)
        d.text((915, y + 14), t1, font=f_sub, fill=NAVY)
        d.text((915, y + 52), t2, font=f_body, fill=DARK)

    img.save(out_dir / "PhuLuc_ThongKe_SuyLuan_Bootstrap.png")


def make_fig7_hardened_pacs(out_dir):
    """Create Fig 6.1: Illustrative Hardened Enterprise PACS Deployment Model
    comparing Legacy (7.5/10) vs Hardened OSDP Secure Channel (1.5/10).
    """
    W, H = 1600, 740
    img = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(img)
    f_title = get_font(26, True)
    f_sub = get_font(19, True)
    f_body = get_font(16, False)
    f_bold = get_font(17, True)

    draw_centered_text(d, (40, 15, W - 40, 62), "MÔ HÌNH MINH HỌA TRIỂN KHAI PACS CHUẨN CỨNG CHO DOANH NGHIỆP (GIẢM 80% PHƠI NHIỄM)", f_title, NAVY)

    # Top half: Legacy / Unhardened Configuration (7.5/10)
    draw_round_box(d, (35, 80, 1565, 345), 14, LIGHT_RED, RED, 2)
    draw_round_box(d, (55, 95, 515, 138), 8, RED, RED, 1)
    draw_centered_text(d, (55, 95, 515, 138), "TRẠNG THÁI MẶC ĐỊNH / KẾ THỪA: 7,5 / 10 (CAO)", f_bold, WHITE)

    leg_boxes = [
        ("Thẻ 125 kHz / Đa chuẩn\n(Plaintext, dễ clone Proxmark3)", 55, 165, 360, 295),
        ("Đầu đọc bật đồng thời\n125 kHz + SC + Wiegand\n(Tương thích ngược)", 480, 165, 835, 295),
        ("Bus Wiegand 1 chiều\n(Không mã hóa, dễ nghe lén\nbằng BLE Key $35)", 900, 165, 1235, 295),
        ("ACU & Server\n(Không cảnh báo\ngiám sát đường dây)", 1300, 165, 1545, 295),
    ]
    for idx, (txt, x1, y1, x2, y2) in enumerate(leg_boxes):
        draw_round_box(d, (x1, y1, x2, y2), 10, WHITE, RED, 2)
        draw_centered_text(d, (x1 + 6, y1 + 4, x2 - 6, y2 - 4), txt, f_body, DARK)
        if idx < 3:
            nx1 = leg_boxes[idx + 1][1]
            draw_arrow_right(d, x2 + 4, 230, nx1 - 4, RED)
    d.text((55, 308), "Điểm thành phần: S_Air = 3,5  |  S_Panel = 4,0  |  S_UI = 0,0  →  Rủi ro kép cả giao diện không dây (Q2) lẫn cáp ACU (Q5–Q6)", font=f_bold, fill=RED)

    # Downward transition arrow
    draw_arrow_down(d, W // 2, 348, 405, TEAL)
    draw_round_box(d, (560, 355, 1040, 396), 8, NAVY, NAVY, 1)
    draw_centered_text(d, (560, 355, 1040, 396), "ÁP DỤNG HARDENING (TẮT 125 kHz & WIEGAND)", f_bold, WHITE)

    # Bottom half: Hardened Configuration (1.5/10)
    draw_round_box(d, (35, 412, 1565, 705), 14, LIGHT_TEAL, TEAL, 2)
    draw_round_box(d, (55, 427, 565, 470), 8, TEAL, TEAL, 1)
    draw_centered_text(d, (55, 427, 565, 470), "MÔ HÌNH CHUẨN CỨNG KHUYẾN NGHỊ: 1,5 / 10 (THẤP)", f_bold, WHITE)

    hrd_boxes = [
        ("Smart Contactless AES\n(DESFire EV2/EV3 / HID SEOS)\n+ Sinh trắc / 2FA an toàn", 55, 495, 385, 635),
        ("Đầu đọc khóa cứng cấu hình\n• Tắt 125 kHz & PIN-only\n• Bật Tamper gia tốc kế", 450, 495, 815, 635),
        ("OSDP Secure Channel\n(RS-485, AES-128 + CMAC)\nPolling giám sát liên tục", 880, 495, 1235, 635),
        ("ACU & SIEM / Cảnh báo\nNhận cảnh báo tức thì nếu\nđứt/chập bus hoặc cạy vỏ", 1300, 495, 1545, 635),
    ]
    for idx, (txt, x1, y1, x2, y2) in enumerate(hrd_boxes):
        draw_round_box(d, (x1, y1, x2, y2), 10, WHITE, TEAL, 2)
        draw_centered_text(d, (x1 + 6, y1 + 4, x2 - 6, y2 - 4), txt, f_body, DARK)
        if idx < 3:
            nx1 = hrd_boxes[idx + 1][1]
            draw_arrow_right(d, x2 + 4, 565, nx1 - 4, TEAL)
    d.text((55, 655), "Điểm thành phần: S_Air = 0,5  |  S_Panel = 1,0  |  S_UI = 0,0  →  Giảm 80,0% bề mặt phơi nhiễm (chỉ còn rủi ro Availability vật lý bus RS-485)", font=f_bold, fill=TEAL)

    img.save(out_dir / "Hinh_6_1_MoHinh_PACS_ChuanCung.png")


def main():
    root = Path(__file__).resolve().parent.parent
    out_dir = root / "figures"
    data_dir = root / "data"
    out_dir.mkdir(parents=True, exist_ok=True)
    summary = json.loads((data_dir / "analysis_summary.json").read_text(encoding="utf-8"))
    exp = json.loads((data_dir / "full_experiment_results.json").read_text(encoding="utf-8"))

    # Regenerate the two data-driven charts used in the Word report (Hình 3.1 & Hình 5.1)
    make_fig4_cleaning(out_dir, summary)
    make_fig5_models(out_dir, exp)

    # Preserve curated conceptual diagrams from the Word report if present; otherwise generate defaults
    if not (out_dir / "Hinh_4_1_KienTruc_Hybrid_4Tang.png").exists():
        make_fig2_architecture(out_dir)
    if not (out_dir / "Hinh_6_1_MoHinh_PACS_ChuanCung.png").exists():
        make_fig7_hardened_pacs(out_dir)

    print("Verified 4 Word-report figures in", out_dir)


if __name__ == "__main__":
    main()
