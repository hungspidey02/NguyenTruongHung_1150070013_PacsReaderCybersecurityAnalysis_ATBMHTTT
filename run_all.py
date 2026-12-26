"""End-to-end reproducible runner for the PACS Reader Cybersecurity Analysis project.
Executes all pipeline stages in order to regenerate data/, figures/, and docs/.
"""

import subprocess
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"

PIPELINE_STEPS = [
    ("1/5", "Số hóa Table 1, làm sạch dữ liệu & tính điểm CIA", "analyze_paper_data.py"),
    ("2/5", "Huấn luyện mô hình đối chứng & kiểm định suy luận thống kê", "run_full_experiments.py"),
    ("3/5", "Tạo & kiểm tra 4 hình ảnh biểu đồ báo cáo Word (figures/)", "generate_report_figures.py"),
    ("4/5", "Xuất bảng tính Excel tổng hợp (5 sheets)", "export_excel.py"),
    ("5/5", "Xuất bộ slide báo cáo 15 trang (.pptx)", "build_slides.py"),
]


def main():
    print("=" * 70)
    print("PACS READER CYBERSECURITY ANALYSIS — REPRODUCIBLE PIPELINE")
    print("=" * 70)
    for step_id, desc, script_name in PIPELINE_STEPS:
        script_path = SRC / script_name
        print(f"\n[{step_id}] {desc} ({script_name})...")
        subprocess.run([sys.executable, str(script_path)], cwd=str(ROOT), check=True)
    print("\n" + "=" * 70)
    print("Hoàn tất toàn bộ pipeline! Kiểm tra thư mục data/, figures/, docs/.")
    print("=" * 70)


if __name__ == "__main__":
    main()
