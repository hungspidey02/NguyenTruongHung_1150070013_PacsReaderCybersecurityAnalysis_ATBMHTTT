"""Export digitized Table 1 (raw & cleaned), comparison statistics, backwards-compatibility
analysis, and CIA-weighted exposure scoring to a formatted Excel workbook with live formulas
and native Excel charts.
"""

import json
from pathlib import Path
import xlsxwriter
from analyze_paper_data import RAW_TABLE_1, CLEAN_FIXES, apply_cleaning


def main():
    root = Path(__file__).resolve().parent.parent
    summary_path = root / "data" / "analysis_summary.json"
    data = json.loads(summary_path.read_text(encoding="utf-8"))
    cleaned_rows = apply_cleaning(RAW_TABLE_1)

    docs_dir = root / "docs"
    docs_dir.mkdir(parents=True, exist_ok=True)
    out_xlsx = docs_dir / "AccessControlReader_2026_Data_Analysis.xlsx"
    wb = xlsxwriter.Workbook(str(out_xlsx))

    # Formats
    f_title = wb.add_format({"bold": True, "font_size": 14, "font_color": "#0F2942", "font_name": "Segoe UI"})
    f_sub = wb.add_format({"italic": True, "font_size": 10, "font_color": "#475569", "font_name": "Segoe UI"})
    f_hdr = wb.add_format({
        "bold": True, "font_size": 10.5, "font_color": "#FFFFFF", "bg_color": "#0F2942",
        "align": "center", "valign": "vcenter", "border": 1, "text_wrap": True, "font_name": "Segoe UI"
    })
    f_hdr_sub = wb.add_format({
        "bold": True, "font_size": 10, "font_color": "#0F2942", "bg_color": "#DBEAFE",
        "align": "center", "valign": "vcenter", "border": 1, "font_name": "Segoe UI"
    })
    f_cell = wb.add_format({"font_size": 10, "border": 1, "valign": "vcenter", "font_name": "Segoe UI"})
    f_num = wb.add_format({"font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "font_name": "Segoe UI"})
    f_dec = wb.add_format({"font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "num_format": "0.0", "font_name": "Segoe UI"})
    f_pct = wb.add_format({"font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "num_format": "0.00%", "font_name": "Segoe UI"})
    f_bold_num = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#F1F5F9", "font_name": "Segoe UI"})
    f_bold_pct = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#F1F5F9", "num_format": "0.00%", "font_name": "Segoe UI"})
    f_changed = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#FEF3C7", "font_color": "#B45309", "font_name": "Segoe UI"})
    f_high = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#FEE2E2", "font_color": "#991B1B", "font_name": "Segoe UI"})
    f_med = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#FEF3C7", "font_color": "#92400E", "font_name": "Segoe UI"})
    f_low = wb.add_format({"bold": True, "font_size": 10, "border": 1, "align": "center", "valign": "vcenter", "bg_color": "#CCFBF1", "font_color": "#0F766E", "font_name": "Segoe UI"})

    cols_meta = [
        ("Reader", 30), ("Vendor", 18),
        ("BT", 7), ("SC", 7), ("125kHz", 8), ("Other", 16),
        ("Wiegand", 9), ("Clock/Data", 11), ("OSDP", 8), ("SSCP", 8),
        ("LED", 7), ("Buzzer", 8), ("Text", 7), ("Keypad", 8),
    ]
    col_keys = ["reader", "vendor", "BT", "SC", "125", "Other", "W", "C", "O", "S", "L", "B", "T", "K"]
    numeric_col_indices = [2, 3, 4, 6, 7, 8, 9, 10, 11, 12, 13]

    def write_table1_sheet(ws, title, subtitle, rows, highlight_fixes=False):
        ws.write(0, 0, title, f_title)
        ws.write(1, 0, subtitle, f_sub)
        # Group headers row 3
        ws.merge_range(2, 0, 2, 1, "Định danh thiết bị", f_hdr_sub)
        ws.merge_range(2, 2, 2, 5, "Credential Technology", f_hdr_sub)
        ws.merge_range(2, 6, 2, 9, "Transmission Method", f_hdr_sub)
        ws.merge_range(2, 10, 2, 13, "User Interface (UI)", f_hdr_sub)

        for c_i, (cname, cwidth) in enumerate(cols_meta):
            ws.set_column(c_i, c_i, cwidth)
            ws.write(3, c_i, cname, f_hdr)
        ws.set_row(3, 24)

        for r_idx, row in enumerate(rows):
            excel_r = 4 + r_idx
            fixes = CLEAN_FIXES.get(row["reader"], {}) if highlight_fixes else {}
            for c_i, key in enumerate(col_keys):
                val = row[key]
                if c_i in (0, 1, 5):
                    ws.write(excel_r, c_i, val if val != "" else "-", f_cell)
                else:
                    fmt = f_changed if key in fixes else f_num
                    ws.write(excel_r, c_i, val, fmt)

        # Summary rows (row 20: Count, row 21: %)
        sum_r = 4 + len(rows)
        pct_r = sum_r + 1
        ws.write(sum_r, 0, "Tổng số đầu đọc hỗ trợ (n=16)", f_bold_num)
        ws.write(sum_r, 1, "", f_bold_num)
        ws.write(pct_r, 0, "Tỷ lệ hỗ trợ (%)", f_bold_num)
        ws.write(pct_r, 1, "", f_bold_num)

        for c_i in range(2, 14):
            col_ltr = xlsxwriter.utility.xl_col_to_name(c_i)
            if c_i in numeric_col_indices:
                ws.write_formula(sum_r, c_i, f"=SUM({col_ltr}5:{col_ltr}20)", f_bold_num)
                ws.write_formula(pct_r, c_i, f"={col_ltr}21/16", f_bold_pct)
            else:
                ws.write_formula(sum_r, c_i, f'=COUNTIF({col_ltr}5:{col_ltr}20,"<>-")', f_bold_num)
                ws.write_formula(pct_r, c_i, f"={col_ltr}21/16", f_bold_pct)

    # 1. Raw Table 1
    ws_raw = wb.add_worksheet("Raw_Table1_Original")
    write_table1_sheet(
        ws_raw,
        "DỮ LIỆU SỐ HÓA GỐC — TABLE 1 (TRANG 10)",
        "Nguồn: Jones, Williams & Anthi (2026), Journal of Cybersecurity, 12(1), 1–22. Quy ước: 1 = Hỗ trợ (Y), 0 = Không đánh dấu.",
        RAW_TABLE_1,
        highlight_fixes=False,
    )

    # 2. Cleaned Table 1
    ws_cln = wb.add_worksheet("Cleaned_Table1_Reconciled")
    write_table1_sheet(
        ws_cln,
        "DỮ LIỆU SAU LÀM SẠCH & ĐỐI CHIẾU DATASHEET (TR. 7–10)",
        "Các ô tô màu vàng cam là giá trị được bổ sung/hiệu chỉnh theo mô tả văn bản chính thức trong bài báo gốc (tr. 7–9).",
        cleaned_rows,
        highlight_fixes=True,
    )

    # Log of 5 cleaned records below Cleaned Table 1
    ws_cln.write(23, 0, "NHẬT KÝ 5 BẢN GHI ĐƯỢC LÀM SẠCH", f_title)
    log_headers = ["Đầu đọc", "Table 1 gốc", "Văn bản Datasheet (tr. 7–9)", "Giá trị cập nhật"]
    for i, h in enumerate(log_headers):
        ws_cln.write(24, i, h, f_hdr)
    ws_cln.merge_range(24, 1, 24, 2, "Table 1 gốc", f_hdr)
    ws_cln.merge_range(24, 3, 24, 6, "Mô tả văn bản trong bài báo (tr. 7–9)", f_hdr)
    ws_cln.merge_range(24, 7, 24, 10, "Hành động làm sạch áp dụng", f_hdr)

    logs = [
        ("HID iCLASS SE R10", "SC | W, C | L, B", "Biến thể sau đọc thêm 125 kHz và hỗ trợ OSDP (tr. 7)", "125kHz: 0 -> 1; OSDP: 0 -> 1"),
        ("HID iCLASS SE RKLB40", "SC, Finger | W, C | L, B, T", "Có module cắm thêm OSDP và bàn phím Keypad (tr. 7)", "OSDP: 0 -> 1; Keypad: 0 -> 1"),
        ("HID Signo 20K Reader", "BT, SC, 125 | W | L, B", "Văn bản tr. 7 nêu rõ có Keypad ('20K' & mô tả)", "Keypad: 0 -> 1"),
        ("WaveLynx ET-10", "BT, SC, 125 | W, O | L, B", "Truyền qua Wiegand, Clock & Data, và OSDP (tr. 9)", "Clock/Data: 0 -> 1"),
        ("WaveLynx ET-25", "BT, SC, 125 | W, S | L, B, K", "Hỗ trợ W, C, O; không hỗ trợ SSCP (lệch cột, tr. 9)", "SSCP: 1 -> 0; OSDP: 0 -> 1; Clock/Data: 0 -> 1"),
    ]
    for idx, (rname, orig, desc, act) in enumerate(logs):
        rr = 25 + idx
        ws_cln.write(rr, 0, rname, f_cell)
        ws_cln.merge_range(rr, 1, rr, 2, orig, f_cell)
        ws_cln.merge_range(rr, 3, rr, 6, desc, f_cell)
        ws_cln.merge_range(rr, 7, rr, 10, act, f_cell)

    # 3. Comparison Raw vs Clean (Slide 10 data + chart)
    ws_cmp = wb.add_worksheet("Comparison_Raw_vs_Clean")
    ws_cmp.write(0, 0, "SO SÁNH THỐNG KÊ TRƯỚC VÀ SAU LÀM SẠCH DỮ LIỆU (SLIDE 10)", f_title)
    ws_cmp.write(1, 0, "Tất cả số lượng và tỷ lệ đều tính bằng công thức tham chiếu trực tiếp sang Raw_Table1_Original và Cleaned_Table1_Reconciled.", f_sub)
    cmp_headers = ["Đặc trưng / Công nghệ", "Cột gốc", "SL Gốc", "Tỷ lệ Gốc (%)", "SL Sau làm sạch", "Tỷ lệ Sau làm sạch (%)", "Chênh lệch (đầu đọc)"]
    cmp_widths = [24, 10, 12, 16, 18, 22, 20]
    for i, (h, w) in enumerate(zip(cmp_headers, cmp_widths)):
        ws_cmp.set_column(i, i, w)
        ws_cmp.write(3, i, h, f_hdr)

    cmp_items = [
        ("Bluetooth (BT)", "C"),
        ("Smart Contactless (SC)", "D"),
        ("125 kHz Proximity", "E"),
        ("Wiegand", "G"),
        ("Clock / Data", "H"),
        ("OSDP", "I"),
        ("SSCP", "J"),
        ("LED", "K"),
        ("Buzzer / Speaker", "L"),
        ("Text Display", "M"),
        ("Keypad", "N"),
    ]
    for idx, (label, col_ltr) in enumerate(cmp_items):
        rr = 4 + idx
        ws_cmp.write(rr, 0, label, f_cell)
        ws_cmp.write(rr, 1, col_ltr, f_num)
        ws_cmp.write_formula(rr, 2, f"=Raw_Table1_Original!{col_ltr}21", f_num)
        ws_cmp.write_formula(rr, 3, f"=Raw_Table1_Original!{col_ltr}22", f_pct)
        ws_cmp.write_formula(rr, 4, f"=Cleaned_Table1_Reconciled!{col_ltr}21", f_num)
        ws_cmp.write_formula(rr, 5, f"=Cleaned_Table1_Reconciled!{col_ltr}22", f_pct)
        ws_cmp.write_formula(rr, 6, f"=E{rr+1}-C{rr+1}", f_num)

    chart10 = wb.add_chart({"type": "column"})
    chart10.add_series({
        "name": "Table 1 gốc (%)",
        "categories": ["Comparison_Raw_vs_Clean", 4, 0, 14, 0],
        "values": ["Comparison_Raw_vs_Clean", 4, 3, 14, 3],
        "fill": {"color": "#1D4ED8"},
        "data_labels": {"value": True, "num_format": "0.0%"},
    })
    chart10.add_series({
        "name": "Sau làm sạch (%)",
        "categories": ["Comparison_Raw_vs_Clean", 4, 0, 14, 0],
        "values": ["Comparison_Raw_vs_Clean", 4, 5, 14, 5],
        "fill": {"color": "#0D9488"},
        "data_labels": {"value": True, "num_format": "0.0%"},
    })
    chart10.set_title({"name": "So sánh tỷ lệ công nghệ trên 16 đầu đọc (Gốc vs Làm sạch)"})
    chart10.set_y_axis({"min": 0, "max": 1.1, "num_format": "0%"})
    chart10.set_size({"width": 720, "height": 380})
    ws_cmp.insert_chart("A17", chart10)

    # 4. Backwards Compatibility (Slide 11)
    ws_bc = wb.add_worksheet("Backwards_Compatibility")
    ws_bc.write(0, 0, "PHÂN TÍCH TƯƠNG THÍCH NGƯỢC GIAO THỨC (SLIDE 11)", f_title)
    ws_bc.write(1, 0, "Tính bằng hàm COUNTIF / COUNTIFS tham chiếu trực tiếp sang sheet Cleaned_Table1_Reconciled.", f_sub)
    for i, (h, w) in enumerate(zip(["Nhóm cấu hình", "Số lượng đầu đọc", "Tỷ lệ trên 16 đầu đọc", "Công thức / Ý nghĩa"], [34, 18, 22, 48])):
        ws_bc.set_column(i, i, w)
        ws_bc.write(3, i, h, f_hdr)

    bc_rows = [
        ("Hỗ trợ Wiegand", '=COUNTIF(Cleaned_Table1_Reconciled!G5:G20,1)', "=B5/16", "Giao thức plaintext phổ biến nhất"),
        ("Hỗ trợ OSDP", '=COUNTIF(Cleaned_Table1_Reconciled!I5:I20,1)', "=B6/16", "Giao thức có Secure Channel (AES-128)"),
        ("Có OSDP nhưng vẫn giữ Wiegand/C&D", '=COUNTIFS(Cleaned_Table1_Reconciled!I5:I20,1,Cleaned_Table1_Reconciled!G5:G20,1)+COUNTIFS(Cleaned_Table1_Reconciled!I5:I20,1,Cleaned_Table1_Reconciled!G5:G20,0,Cleaned_Table1_Reconciled!H5:H20,1)', "=B7/16", "11/12 đầu đọc OSDP vẫn giữ đường truyền plaintext"),
        ("Có OSDP nhưng vẫn giữ 125 kHz", '=COUNTIFS(Cleaned_Table1_Reconciled!I5:I20,1,Cleaned_Table1_Reconciled!E5:E20,1)', "=B8/16", "7/12 đầu đọc OSDP vẫn đọc thẻ 125 kHz dễ clone"),
        ("Chỉ OSDP (loại bỏ Wiegand, C&D & 125 kHz)", '=COUNTIFS(Cleaned_Table1_Reconciled!I5:I20,1,Cleaned_Table1_Reconciled!G5:G20,0,Cleaned_Table1_Reconciled!H5:H20,0,Cleaned_Table1_Reconciled!E5:E20,0)', "=B9/16", "Chỉ HID Signo Biometric Reader 25B đạt cấu hình cứng này"),
    ]
    for idx, (lbl, f_cnt, f_p, note) in enumerate(bc_rows):
        rr = 4 + idx
        ws_bc.write(rr, 0, lbl, f_cell)
        ws_bc.write_formula(rr, 1, f_cnt, f_num)
        ws_bc.write_formula(rr, 2, f_p, f_pct)
        ws_bc.write(rr, 3, note, f_cell)

    chart11 = wb.add_chart({"type": "column"})
    chart11.add_series({
        "name": "Số lượng đầu đọc",
        "categories": ["Backwards_Compatibility", 4, 0, 8, 0],
        "values": ["Backwards_Compatibility", 4, 1, 8, 1],
        "fill": {"color": "#0F2942"},
        "data_labels": {"value": True},
    })
    chart11.set_title({"name": "Tỷ lệ đồng tồn tại giao thức an toàn & kế thừa (n = 16)"})
    chart11.set_y_axis({"min": 0, "max": 18})
    chart11.set_legend({"none": True})
    chart11.set_size({"width": 660, "height": 360})
    ws_bc.insert_chart("A11", chart11)

    # 5. Exposure Scoring Model (Slide 11 & 13)
    ws_exp = wb.add_worksheet("Exposure_Scoring_Model")
    ws_exp.write(0, 0, "MÔ HÌNH KẾT HỢP: CHẤM ĐIỂM PHƠI NHIỄM BỀ MẶT TẤN CÔNG (SLIDE 12–13)", f_title)
    ws_exp.write(1, 0, "Điểm S_Air, S_Panel, S_UI, Tổng điểm và Phân tầng được tính bằng công thức Excel từ Cleaned_Table1_Reconciled.", f_sub)

    exp_headers = ["Đầu đọc (Reader)", "Hãng", "S_Air (0–4.5)", "S_Panel (1–4)", "S_UI (0–1.5)", "Tổng điểm (0–10)", "Phân tầng rủi ro"]
    exp_widths = [30, 18, 14, 14, 14, 17, 36]
    for i, (h, w) in enumerate(zip(exp_headers, exp_widths)):
        ws_exp.set_column(i, i, w)
        ws_exp.write(3, i, h, f_hdr)

    for idx, prof in enumerate(data["exposure_profiles"]):
        rr = 4 + idx
        c_row = rr + 1  # matches row 5..20 in Cleaned_Table1_Reconciled
        ws_exp.write_formula(rr, 0, f"=Cleaned_Table1_Reconciled!A{c_row}", f_cell)
        ws_exp.write_formula(rr, 1, f"=Cleaned_Table1_Reconciled!B{c_row}", f_cell)
        # S_Air: +3 if 125kHz(E)=1 or Other(F)="Magnetic Stripe"; +1 if BT(C)=1; +0.5 if SC(D)=1
        f_air = (
            f'=IF(OR(Cleaned_Table1_Reconciled!E{c_row}=1,Cleaned_Table1_Reconciled!F{c_row}="Magnetic Stripe"),3,0)'
            f'+IF(Cleaned_Table1_Reconciled!C{c_row}=1,1,0)'
            f'+IF(Cleaned_Table1_Reconciled!D{c_row}=1,0.5,0)'
        )
        # S_Panel: +4 if (W or C) and not (O or S); +2.5 if (W or C) and (O or S); else +1
        f_panel = (
            f'=IF(AND(OR(Cleaned_Table1_Reconciled!G{c_row}=1,Cleaned_Table1_Reconciled!H{c_row}=1),'
            f'NOT(OR(Cleaned_Table1_Reconciled!I{c_row}=1,Cleaned_Table1_Reconciled!J{c_row}=1))),4,'
            f'IF(AND(OR(Cleaned_Table1_Reconciled!G{c_row}=1,Cleaned_Table1_Reconciled!H{c_row}=1),'
            f'OR(Cleaned_Table1_Reconciled!I{c_row}=1,Cleaned_Table1_Reconciled!J{c_row}=1)),2.5,1))'
        )
        # S_UI: +1 if K(N)=1; +0.5 if T(M)=1
        f_ui = f'=IF(Cleaned_Table1_Reconciled!N{c_row}=1,1,0)+IF(Cleaned_Table1_Reconciled!M{c_row}=1,0.5,0)'
        f_tot = f'=SUM(C{rr+1}:E{rr+1})'
        f_tier = f'=IF(F{rr+1}>=6.5,"Cao (Legacy / Rủi ro kép)",IF(F{rr+1}>=4,"Trung bình (Đa giao thức chuyển tiếp)","Thấp (Chỉ truyền thông mã hóa / Sinh trắc)"))'

        ws_exp.write_formula(rr, 2, f_air, f_dec)
        ws_exp.write_formula(rr, 3, f_panel, f_dec)
        ws_exp.write_formula(rr, 4, f_ui, f_dec)
        ws_exp.write_formula(rr, 5, f_tot, f_dec)
        tier_fmt = f_high if prof["total"] >= 6.5 else (f_med if prof["total"] >= 4.0 else f_low)
        ws_exp.write_formula(rr, 6, f_tier, tier_fmt)

    # Tier summary table
    ws_exp.write(21, 0, "TỔNG HỢP PHÂN TẦNG RỦI RO (16 ĐẦU ĐỌC)", f_title)
    for i, h in enumerate(["Mức phơi nhiễm", "Số lượng", "Tỷ lệ (%)"]):
        ws_exp.write(22, i, h, f_hdr)
    tiers = [
        ("Cao (Legacy / Rủi ro kép)", f_high),
        ("Trung bình (Đa giao thức chuyển tiếp)", f_med),
        ("Thấp (Chỉ truyền thông mã hóa / Sinh trắc)", f_low),
    ]
    for idx, (tlabel, tfmt) in enumerate(tiers):
        rr = 23 + idx
        ws_exp.write(rr, 0, tlabel, tfmt)
        ws_exp.write_formula(rr, 1, f'=COUNTIF(G5:G20,"{tlabel}")', f_num)
        ws_exp.write_formula(rr, 2, f'=B{rr+1}/16', f_pct)

    # Case study table
    ws_exp.write(27, 0, "ĐỊNH LƯỢNG CASE STUDY (TR. 19–20): WIEGAND VS OSDP SECURE CHANNEL", f_title)
    for i, h in enumerate(["Cấu hình triển khai", "S_Air", "S_Panel", "S_UI", "Tổng điểm", "Mức giảm phơi nhiễm"]):
        ws_exp.write(28, i, h, f_hdr)
    cs = data["case_study"]
    ws_exp.write(29, 0, "Wiegand + 125 kHz (Cấu hình kế thừa)", f_cell)
    ws_exp.write(29, 1, cs["legacy_wiegand_125"]["air"], f_dec)
    ws_exp.write(29, 2, cs["legacy_wiegand_125"]["panel"], f_dec)
    ws_exp.write(29, 3, cs["legacy_wiegand_125"]["ui"], f_dec)
    ws_exp.write_formula(29, 4, "=SUM(B30:D30)", f_dec)
    ws_exp.write(29, 5, "-", f_num)

    ws_exp.write(30, 0, "OSDP Secure Channel + SC only (Tắt 125 kHz)", f_cell)
    ws_exp.write(30, 1, cs["hardened_osdp_sc"]["air"], f_dec)
    ws_exp.write(30, 2, cs["hardened_osdp_sc"]["panel"], f_dec)
    ws_exp.write(30, 3, cs["hardened_osdp_sc"]["ui"], f_dec)
    ws_exp.write_formula(30, 4, "=SUM(B31:D31)", f_dec)
    ws_exp.write_formula(30, 5, "=(E30-E31)/E30", f_pct)

    chart13 = wb.add_chart({"type": "bar"})
    chart13.add_series({
        "name": "Tổng điểm phơi nhiễm (0–10)",
        "categories": ["Exposure_Scoring_Model", 4, 0, 19, 0],
        "values": ["Exposure_Scoring_Model", 4, 5, 19, 5],
        "fill": {"color": "#1D4ED8"},
        "data_labels": {"value": True, "num_format": "0.0"},
    })
    chart13.set_title({"name": "Điểm phơi nhiễm bề mặt tấn công trên toàn bộ 16 đầu đọc (0–10)"})
    chart13.set_x_axis({"min": 0, "max": 10})
    chart13.set_legend({"none": True})
    chart13.set_size({"width": 660, "height": 460})
    ws_exp.insert_chart("I4", chart13)

    wb.close()
    print(f"Exported Excel workbook: {out_xlsx}")


if __name__ == "__main__":
    main()
