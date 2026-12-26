# Cấu tạo đầu đọc kiểm soát dưới góc nhìn an ninh mạng (PACS Reader Cybersecurity Analysis)

[![Python 3.10+](https://img.shields.io/badge/Python-3.10%2B-blue.svg)](https://www.python.org/)
[![License: Academic](https://img.shields.io/badge/Usage-Academic%20Research-teal.svg)]()

Kho lưu trữ mã nguồn, dữ liệu số hóa, sơ đồ kiến trúc, bảng biểu Excel và biểu đồ thực nghiệm cho **Báo cáo môn học An toàn và Bảo mật Hệ thống Thông tin**:

> **Đề tài:** *Cấu tạo đầu đọc kiểm soát dưới góc nhìn an ninh mạng*  
> **Dựa trên bài báo gốc:** Peter Jones, Lowri Williams, & Eirini Anthi (2026). *The anatomy of an access control reader: a cybersecurity perspective*. *Journal of Cybersecurity*, 12(1), 1–22. DOI: [10.1093/cybsec/tyag008](https://doi.org/10.1093/cybsec/tyag008)  
> **Sinh viên thực hiện:** Nguyễn Trường Hưng (MSSV: `1150070013` — Lớp: `11_ĐH_TMĐT`)  
> **Giảng viên hướng dẫn:** ThS. Phạm Trọng Huynh  
> **Đơn vị:** Khoa Công nghệ Thông tin — Trường Đại học Tài nguyên và Môi trường TP.HCM

---

## 1. Giới thiệu Project

Đề tài số hóa và kiểm chứng dữ liệu cấu hình **16 đầu đọc kiểm soát truy cập vật lý (PACS)** từ **6 hãng sản xuất** (`HID Global`, `3millID`, `Allegion/Schlage`, `Farpointe Data`, `STid`, `WaveLynx`) trong bài báo gốc năm 2026, đồng thời khắc phục các hạn chế về dữ liệu và đánh giá định tính bằng:

1. **Làm sạch dữ liệu 4 bước:** Đối chiếu chéo `Table 1` (trang 10) với phần mô tả *Datasheet* (trang 7–9) để xử lý 5 bản ghi thiếu biến thể/module hoặc lệch cột (`HID iCLASS SE R10`, `HID iCLASS SE RKLB40`, `HID Signo 20K Reader`, `WaveLynx ET-10`, `WaveLynx ET-25`).
2. **Mô hình Hybrid 4 tầng (Anatomy + CIA Risk Scoring):** Kết hợp khung giải phẫu chức năng (`Fig. 24`) và 7 câu hỏi trinh sát (`Fig. 25`) với hàm chấm điểm phơi nhiễm định lượng theo bộ ba CIA trên thang `[1,0; 10,0]`:
   $$S_{\text{Total}} = S_{\text{Air}}(0\text{–}4{,}5) + S_{\text{Panel}}(1{,}0\text{–}4{,}0) + S_{\text{UI}}(0\text{–}1{,}5)$$
3. **Đối chứng thực nghiệm & Độ khớp huấn luyện:** Đánh giá 3 baseline đơn trục (`Fig. 25 Qualitative`, `Panel-Only`, `Air-Only`) và 4 mô hình ML surrogate thuần Python (`Bernoulli Naive Bayes`, `Logistic Regression L2`, `CART Decision Tree`, `k-NN`) theo giao thức **LOOCV** và **Stratified 4-Fold CV** (lặp 5 hạt giống).
4. **Kiểm định thống kê suy luận phi tham số:** Thực hiện các kiểm định chính xác (*Exact Mann-Whitney U*, *Fisher's Exact Test*, *Spearman Rank Correlation*, *Bootstrap 95% CI* với 5.000 lần lấy mẫu lại, và *Exact Paired Permutation Test*).

---

## 2. Cấu trúc thư mục

```text
pacs-reader-cybersecurity-analysis/
├── README.md                                    # Tài liệu giới thiệu & hướng dẫn chạy project
├── requirements.txt                             # Danh sách thư viện Python cần thiết
├── .gitignore                                   # Cấu hình loại trừ tệp tạm, cache
├── run_all.py                                   # Script chạy toàn bộ pipeline từ đầu đến cuối
├── src/                                         # Mã nguồn xử lý, mô hình, thống kê & trực quan hóa
│   ├── analyze_paper_data.py                    # Số hóa Table 1, làm sạch dữ liệu & tính điểm CIA
│   ├── run_full_experiments.py                  # Huấn luyện đối chứng ML (LOOCV/4-Fold) & kiểm định suy luận
│   ├── generate_report_figures.py               # Sinh/kiểm tra 4 hình vẽ & biểu đồ PNG (Hình 3.1–6.1)
│   ├── export_excel.py                          # Xuất bảng tính Excel 5 sheet dùng công thức động
│   └── build_slides.py                          # Xuất bộ slide báo cáo 15 trang (.pptx)
├── data/                                        # Dữ liệu đầu vào/ra (CSV & JSON)
│   ├── raw_table1_16_readers.csv                # Dữ liệu thô số hóa từ Table 1 gốc
│   ├── cleaned_table1_16_readers.csv            # Dữ liệu sau làm sạch kèm điểm & mức phơi nhiễm
│   ├── analysis_summary.json                    # Kết quả thống kê mô tả & Case Study
│   └── full_experiment_results.json             # Kết quả thực nghiệm ML & kiểm định p-value
├── figures/                                     # 4 hình ảnh sơ đồ & biểu đồ sử dụng trong báo cáo Word
│   ├── Hinh_3_1_SoSanh_LamSach_Table1.png       # Hình 3.1. So sánh tỷ lệ hỗ trợ công nghệ trước và sau làm sạch dữ liệu (%)
│   ├── Hinh_4_1_KienTruc_Hybrid_4Tang.png       # Hình 4.1. Kiến trúc mô hình Hybrid 4 tầng kết hợp Anatomy + CIA Risk Scoring
│   ├── Hinh_5_1_DoiChung_MoHinh_HuanLuyen.png   # Hình 5.1. Đối chứng mô hình liên quan & Đánh giá độ khớp huấn luyện (n = 16)
│   └── Hinh_6_1_MoHinh_PACS_ChuanCung.png       # Hình 6.1. Mô hình minh họa kiến trúc triển khai PACS
└── docs/                                        # Tài liệu bảng biểu & slide minh họa đi kèm
    ├── AccessControlReader_2026_Data_Analysis.xlsx
    └── BaoCao_CuoiKy_AccessControlReader_2026.pptx
```

---

## 3. Hướng dẫn cài đặt và chạy chương trình

### Yêu cầu môi trường
- Python **3.10 trở lên** (đã kiểm thử ổn định trên Python 3.11.9).

### Bước 1: Clone repository và cài đặt thư viện
```bash
git clone https://github.com/hungspidey02/NguyenTruongHung_1150070013_PacsReaderCybersecurityAnalysis_ATBMHTTT.git
cd NguyenTruongHung_1150070013_PacsReaderCybersecurityAnalysis_ATBMHTTT
pip install -r requirements.txt
```

### Bước 2: Chạy toàn bộ pipeline tự động
```bash
python run_all.py
```
Lệnh trên sẽ lần lượt thực thi:
1. `src/analyze_paper_data.py` → Tạo `data/raw_table1_16_readers.csv`, `data/cleaned_table1_16_readers.csv`, `data/analysis_summary.json`.
2. `src/run_full_experiments.py` → Chạy đối chứng 7 mô hình + kiểm định thống kê suy luận, xuất `data/full_experiment_results.json`.
3. `src/generate_report_figures.py` → Tạo/kiểm tra 4 hình vẽ & biểu đồ khớp với báo cáo Word trong `figures/`.
4. `src/export_excel.py` → Tạo bảng tính `docs/AccessControlReader_2026_Data_Analysis.xlsx`.
5. `src/build_slides.py` → Tạo bộ slide `docs/BaoCao_CuoiKy_AccessControlReader_2026.pptx`.

Hoặc có thể chạy riêng từng script trong thư mục `src/` tùy nhu cầu kiểm tra.

---

## 4. Tóm tắt kết quả chính tái lập được

- **Làm sạch dữ liệu:** Hiệu chỉnh 5 bản ghi giữa `Table 1` và văn bản Datasheet; tỷ lệ hỗ trợ `OSDP` tăng từ `56,25%` (`9/16`) lên `75,00%` (`12/16`); `SSCP` điều chỉnh về đúng `12,50%` (`2/16`); phát hiện `11/12` đầu đọc OSDP vẫn giữ Wiegand/Clock&Data và `7/12` vẫn giữ `125 kHz`.
- **Thực nghiệm mô hình:** `Bernoulli Naive Bayes` đạt độ ổn định tốt nhất trên cỡ mẫu $n=16$ (`LOOCV Accuracy = 87,50%`, `F1 = 90,00%`, `Generalization Gap = 0,0%`), vượt trội baseline `Fig. 25` gốc (`Accuracy = 62,50%`, `FPR = 85,71%`) và `Panel-Only` (`Recall = 44,44%`).
- **Kiểm định suy luận & Case Study:** Nhóm hỗ trợ `125 kHz` có điểm phơi nhiễm cao hơn rõ rệt (`Mann-Whitney U = 0,0`, `p_exact = 0,000229`; `Fisher's Exact p = 0,004808`; `Spearman rho = 0,6548`). Chuyển từ `Wiegand + 125 kHz` (`7,5/10`) sang `OSDP Secure Channel` (`1,5/10`) giảm **80,0%** điểm phơi nhiễm.
