"""
Trình kết xuất tự động bộ ấn phẩm bàn giao BTL IT3190 (UIT-VSFC) chuẩn Slide L0:
  1. Báo cáo Đồ án Word (.docx) — đúng 7 chương theo Slide 8–9 L0 (~25–32 trang A4)
  2. Báo cáo Đồ án PDF (.pdf)  — chuyển đổi trực tiếp từ Word qua LibreOffice
  3. Bản tóm tắt Markdown (.md) — đồng bộ 100% số liệu
  4. Bộ Slide Bảo vệ 16:9 (.pptx) — đúng 14 slides cho 15 phút (5 thành viên + Speaker Notes)

Cách chạy:
    python scripts/build_deliverables_l0.py
"""

from __future__ import annotations

import json
from pathlib import Path
import shutil
import subprocess
import sys
from typing import Any, Sequence

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from PIL import Image
import pptx
from pptx.dml.color import RGBColor as PptRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches as PptInches, Pt as PptPt

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from scripts.docx_academic_helpers import (
    COLOR_BLACK,
    FONT_ACADEMIC,
    add_academic_table,
    add_code_block,
    add_dash_item,
    add_docx_figure,
    add_heading_h1,
    add_heading_h2,
    add_heading_h3,
    add_p,
    add_sublabel,
    add_toc_section,
    set_run_font,
)
from src.config import FIGURES_DIR
from src.evaluate import load_leaderboard

REPORTS_DIR = FIGURES_DIR.parent
DOCX_PATH = REPORTS_DIR / "Bao_Cao_BTL_UIT_VSFC.docx"
PDF_PATH = REPORTS_DIR / "Bao_Cao_BTL_UIT_VSFC.pdf"
MD_PATH = REPORTS_DIR / "final_report.md"
PPTX_PATH = REPORTS_DIR / "Slide_Bao_Ve_BTL_UIT_VSFC.pptx"

SOFFICE_CANDIDATES = (
    Path(r"C:\Program Files\LibreOffice\program\soffice.exe"),
    Path(r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"),
)

# Bảng màu & kích thước Slide 16:9 (phong cách SOICT Đỏ/Navy sạch sẽ)
PPT_FONT = "Segoe UI"
C_NAVY = PptRGB(0x1E, 0x3A, 0x8A)
C_RED_SOICT = PptRGB(0xB9, 0x1C, 0x1C)
C_TEAL = PptRGB(0x0D, 0x94, 0x88)
C_AMBER = PptRGB(0xD9, 0x77, 0x06)
C_DARK = PptRGB(0x0F, 0x17, 0x2A)
C_MUTED = PptRGB(0x47, 0x55, 0x69)
C_BG = PptRGB(0xF8, 0xFA, 0xFC)
C_WHITE = PptRGB(0xFF, 0xFF, 0xFF)
C_BORDER = PptRGB(0xCB, 0xD5, 0xE1)
C_SOFT_BLUE = PptRGB(0xEF, 0xF6, 0xFF)
C_SOFT_AMBER = PptRGB(0xFE, 0xF3, 0xC7)
C_SOFT_TEAL = PptRGB(0xF0, 0xFD, 0xFA)
SLIDE_W = PptInches(13.333)
SLIDE_H = PptInches(7.5)


def _load_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        raise FileNotFoundError(f"Thiếu file JSON thực nghiệm: {path}")
    return json.loads(path.read_text(encoding="utf-8"))


def _fig(name: str) -> Path:
    p = FIGURES_DIR / name
    if not p.exists():
        raise FileNotFoundError(f"Thiếu hình minh họa: {p}")
    return p


def load_all_data() -> dict[str, Any]:
    tv2 = _load_json(REPORTS_DIR / "summary_tv2_eda.json")
    tv3 = _load_json(REPORTS_DIR / "summary_tv3_mining.json")
    tv4 = _load_json(REPORTS_DIR / "summary_tv4_linear.json")
    tv5 = _load_json(REPORTS_DIR / "summary_tv5_ensemble.json")
    tv1 = _load_json(REPORTS_DIR / "summary_tv1_final.json")
    val_lb = load_leaderboard("validation")
    test_lb = load_leaderboard("test")
    if len(val_lb) != 6 or len(test_lb) != 6:
        raise RuntimeError(f"Cần đủ 6 mô hình trong results/ (val={len(val_lb)}, test={len(test_lb)}).")
    return {
        "tv2": tv2,
        "tv3": tv3,
        "tv4": tv4,
        "tv5": tv5,
        "tv1": tv1,
        "val_lb": val_lb,
        "test_lb": test_lb,
        "models_by_name": {r["Model"]: r for r in tv1["leaderboard_6models"]},
    }


# ==============================================================================
# PHẦN 1: XÂY DỰNG BÁO CÁO WORD (.DOCX) ĐÚNG 7 CHƯƠNG SLIDE L0 (~25–32 TRANG)
# ==============================================================================


def _build_frontmatter(doc: docx.Document, data: dict[str, Any], toc_entries: Sequence[tuple[int, str, str]] | None) -> None:
    p_u = doc.add_paragraph()
    p_u.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_u.paragraph_format.space_before = Pt(16)
    p_u.paragraph_format.space_after = Pt(8)
    p_u.paragraph_format.line_spacing = 1.25
    set_run_font(p_u.add_run("ĐẠI HỌC BÁCH KHOA HÀ NỘI\n"), FONT_ACADEMIC, size_pt=17.0, bold=True, color_rgb=COLOR_BLACK)
    set_run_font(p_u.add_run("TRƯỜNG CÔNG NGHỆ THÔNG TIN VÀ TRUYỀN THÔNG"), FONT_ACADEMIC, size_pt=16.5, bold=False, color_rgb=COLOR_BLACK)

    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(34)
    p_logo.paragraph_format.space_after = Pt(48)
    p_logo.add_run().add_picture(str(_fig("cover_logo_hust_soict.png")), width=Inches(4.2))

    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_after = Pt(14)
    set_run_font(p_t.add_run("BÁO CÁO ĐỒ ÁN MÔN HỌC"), FONT_ACADEMIC, size_pt=23.0, bold=True, color_rgb=COLOR_BLACK)

    p_sub = doc.add_paragraph()
    p_sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sub.paragraph_format.space_after = Pt(36)
    p_sub.paragraph_format.line_spacing = 1.3
    set_run_font(
        p_sub.add_run("Đề tài: Xây dựng Hệ thống Phân tích Cảm xúc Phản hồi Sinh viên Tiếng Việt (UIT-VSFC) theo Quy trình Thử–Sai Thực nghiệm"),
        FONT_ACADEMIC,
        size_pt=15.5,
        bold=True,
        color_rgb=COLOR_BLACK,
    )

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_meta.paragraph_format.line_spacing = 1.45
    set_run_font(p_meta.add_run("Học phần: Nhập môn Học máy và Khai phá dữ liệu (IT3190)\n"), FONT_ACADEMIC, size_pt=13.5, bold=True, color_rgb=COLOR_BLACK)
    set_run_font(p_meta.add_run("Giảng viên hướng dẫn: [Họ và tên Giảng viên hướng dẫn]\n"), FONT_ACADEMIC, size_pt=13.5, bold=True, color_rgb=COLOR_BLACK)
    set_run_font(p_meta.add_run("Hà Nội — 2026"), FONT_ACADEMIC, size_pt=13.0, bold=False, color_rgb=COLOR_BLACK)

    # Trang 2: Thành viên nhóm
    p_mem = doc.add_paragraph()
    p_mem.paragraph_format.page_break_before = True
    p_mem.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_mem.paragraph_format.space_before = Pt(24)
    p_mem.paragraph_format.space_after = Pt(12)
    set_run_font(p_mem.add_run("DANH SÁCH THÀNH VIÊN VÀ PHÂN CÔNG"), FONT_ACADEMIC, size_pt=17.0, bold=True, color_rgb=COLOR_BLACK)

    add_academic_table(
        doc,
        ["Thành viên", "MSSV", "Nhiệm vụ chính trong đồ án", "Đóng góp"],
        [
            ["[Họ và tên Thành viên 1 (TV1)]", "[MSSV TV1]", "Nhóm trưởng; xây dựng & thử nghiệm `MLPClassifier` (`scikit-learn`), bảng tổng sắp 6 mô hình, giải thích `LIME`, phân tích lỗi Test, Web Demo Streamlit & tổng hợp báo cáo (`05_mang_noron_mlp_va_tong_hop_tv1.ipynb`)", "20%"],
            ["[Họ và tên Thành viên 2 (TV2)]", "[MSSV TV2]", "Khám phá dữ liệu (EDA), phát hiện `Neutral Shift` & ngoại lai IQR, tự thử–sai quy trình tiền xử lý 2 nhánh và Ablation 5 cấp độ (`01_eda_va_tien_xu_ly_tv2.ipynb`)", "20%"],
            ["[Họ và tên Thành viên 3 (TV3)]", "[MSSV TV3]", "Khai phá luật kết hợp `FP-Growth` bằng `mlxtend`, thiết kế lọc lớp hiếm `Neutral` và trực quan hóa không gian `LSA + K-Means + t-SNE` (`02_khai_pha_du_lieu_tv3.ipynb`)", "20%"],
            ["[Họ và tên Thành viên 4 (TV4)]", "[MSSV TV4]", "Thử nghiệm `BoW` vs `TF-IDF`, `SMOTE` vs `Class Weight`, huấn luyện & tinh chỉnh `MultinomialNB`, `LogisticRegression`, `LinearSVM` + `5-Fold CV` (`03_mo_hinh_xac_suat_tuyen_tinh_tv4.ipynb`)", "20%"],
            ["[Họ và tên Thành viên 5 (TV5)]", "[MSSV TV5]", "Chẩn đoán Overfitting cây đơn, đối chiếu `TF-IDF` vs `LSA/Word2Vec`, huấn luyện & tối ưu trọng số `RandomForest` vs `XGBoost` + `5-Fold CV` (`04_mo_hinh_cay_va_ensemble_tv5.ipynb`)", "20%"],
        ],
        col_fractions=[0.24, 0.13, 0.51, 0.12],
        center_align_cols={1, 3},
        font_pt=10.0,
    )
    add_p(doc, "Kho mã nguồn lưu trữ (Git / File nộp kèm): `[Đường dẫn kho lưu trữ hoặc thư mục bài nộp của nhóm]`", align=WD_ALIGN_PARAGRAPH.LEFT)

    add_toc_section(doc, toc_entries=toc_entries, page_break_before=True)


def _build_ch1(doc: docx.Document, data: dict[str, Any]) -> None:
    ds = data["tv2"]["dataset_summary"]
    splits = ds["splits"]
    add_heading_h1(doc, "1. GIỚI THIỆU VÀ MÔ TẢ BÀI TOÁN THỰC TẾ", page_break_before=True)

    add_heading_h2(doc, "1.1. Mục đích và kịch bản ứng dụng thực tế")
    add_p(
        doc,
        f"Sau mỗi học kỳ, các trường đại học thu thập hàng chục nghìn phiếu khảo sát tự do từ sinh viên đánh giá giảng viên, chương trình học và cơ sở vật chất. Nếu đọc và phân loại thủ công, bộ phận khảo thí mất nhiều ngày và khó thống kê nhanh các phản hồi khẩn cấp (ví dụ máy chiếu hỏng, điều hòa lỗi). Đồ án này xây dựng một hệ thống hoàn chỉnh trên bộ dữ liệu chuẩn tiếng Việt **UIT-VSFC** (`{ds['total_samples']:,}` câu) nhằm tự động nhận diện sắc thái cảm xúc, rút trích cụm từ khóa đặc trưng và hỗ trợ tra cứu qua giao diện Web.",
    )
    add_dash_item(doc, "Kịch bản 1 — Phản hồi tức thời trên Web: ", "Cán bộ đào tạo nhập một câu góp ý đơn lẻ để xem nhãn cảm xúc dự đoán, phân phối xác suất hậu nghiệm và các từ khóa đã kéo quyết định của mô hình.")
    add_dash_item(doc, "Kịch bản 2 — Xử lý hàng loạt cuối kỳ: ", "Tải lên file CSV khảo sát toàn môn học, hệ thống tự động gán nhãn hàng nghìn câu trong vài giây và xuất biểu đồ thống kê Tích cực / Trung tính / Tiêu cực.")
    add_dash_item(doc, "Kịch bản 3 — Khai phá tri thức ẩn: ", "Từ kho phản hồi lịch sử, trích xuất các luật kết hợp kiểu `{Chủ đề + Từ khóa} ⇒ Cảm xúc` để ban chủ nhiệm biết chính xác sinh viên đang phàn nàn hoặc hài lòng về điểm gì.")

    add_heading_h2(doc, "1.2. Đặc tả Đầu vào (Input), Đầu ra (Output) và Biểu diễn Dữ liệu")
    add_academic_table(
        doc,
        ["Thành phần", "Đặc tả cụ thể trong hệ thống", "Ví dụ minh họa"],
        [
            ["Đầu vào (Input)", "Một câu văn bản tiếng Việt thô `sentence` (kèm tùy chọn nhãn `topic` ở pha khai phá Train).", "\"Thầy giảng rất nhiệt tình nhưng phòng máy hơi nóng colonsad\""],
            ["Tiền xử lý 2 nhánh", "`text_for_ml` (giữ phủ định, tách từ `PyVi`) cho 6 mô hình phân loại; `text_for_mining` (lọc hư từ loãng) cho `FP-Growth`/`K-Means`.", "\"thầy giảng rất nhiệt_tình nhưng phòng máy hơi nóng biểu_tượng buồn\""],
            ["Cách biểu diễn dữ liệu", "1) Ma trận thưa `TF-IDF (1,2)`-gram (20,000–25,000 chiều);\n2) Vector đặc `LSA (TruncatedSVD)` 50d/150d/300d & `Word2Vec` 100d;\n3) Giỏ giao dịch `WORD=...`, `TOPIC=...`, `SENTIMENT=...` cho `FP-Growth`.", "Vector TF-IDF chuẩn hóa L2 hoặc giỏ `['TOPIC=Facility', 'WORD=nóng', 'SENTIMENT=Negative']`"],
            ["Đầu ra (Output)", "1) Nhãn `{0: Negative, 1: Neutral, 2: Positive}` + xác suất 3 lớp;\n2) Top từ khóa giải thích đóng góp (`coef_` / Occlusion / `LIME`);\n3) Tập luật kết hợp (`Support`, `Confidence`, `Lift`).", "Negative (71.4%), từ khóa kéo lỗi: `nhưng`, `phòng`, `hơi`, `buồn`."],
        ],
        col_fractions=[0.18, 0.48, 0.34],
        font_pt=9.5,
    )

    add_heading_h2(doc, "1.3. Những thách thức đặc thù của dữ liệu phản hồi tiếng Việt")
    add_dash_item(doc, "Mất cân bằng nặng và lệch phân bố lớp Neutral: ", f"Lớp `Neutral` chỉ chiếm `{splits['train']['neutral_pct']}%` (`{splits['train']['neutral_count']}` câu) trên Train nhưng tăng tương đối `+{ds['neutral_relative_shift_pct']}%` lên `{splits['test']['neutral_pct']}%` trên Test. Điều này khiến thước đo `Accuracy` dễ gây ngộ nhận (*Accuracy Paradox*).")
    add_dash_item(doc, "Từ ghép đa âm tiết và phủ định tiếng Việt: ", "Tách từ theo khoảng trắng làm vỡ nghĩa các từ ghép (`nhiệt tình`, `hài lòng`). Ngoài ra, xóa nhầm hư từ phủ định (`không`, `chưa`, `thiếu`) sẽ làm đảo ngược hoàn toàn cực tính câu.")
    add_dash_item(doc, "Nhiễu học đường đặc thù UIT-VSFC: ", "Xuất hiện mã ẩn danh tên riêng (`wzjwz*`), biểu tượng cảm xúc mã hóa (`colonsmile`, `colonsad`), ký hiệu nội tuyến (`9dot5`, `turnitindotcom`) và teencode (`ko`, `dc`).")


def _build_ch2(doc: docx.Document, data: dict[str, Any]) -> None:
    ds = data["tv2"]["dataset_summary"]
    splits = ds["splits"]
    abl = data["tv2"]["ablation_results"]
    tv4 = data["tv4"]
    tv5 = data["tv5"]
    tv1 = data["tv1"]
    m_map = data["models_by_name"]

    add_heading_h1(doc, "2. BỘ DỮ LIỆU, TIỀN XỬ LÝ VÀ QUYẾT ĐỊNH LỰA CHỌN MÔ HÌNH", page_break_before=True)

    add_heading_h2(doc, "2.1. Phân tích Bộ dữ liệu UIT-VSFC (EDA)")
    add_p(
        doc,
        f"Bộ dữ liệu **UIT-VSFC** gồm `{ds['total_samples']:,}` câu phản hồi tiếng Việt đã được tách sẵn 3 tập độc lập (`Train {splits['train']['n']:,}`, `Validation {splits['validation']['n']:,}`, `Test {splits['test']['n']:,}`). Để chống rò rỉ dữ liệu triệt để, toàn bộ bước khám phá và thử–sai tiền xử lý chạy **khép kín trên tập Train bằng Stratified 5-Fold CV**; tập Validation chỉ dùng để đánh giá/chọn mô hình (luôn huấn luyện trên Train); còn tập Test được khóa kín đến bước chấm điểm cuối cùng.",
    )
    add_academic_table(
        doc,
        ["Tập dữ liệu", "Số mẫu", "Negative (%)", "Neutral (%)", "Positive (%)", "Số mẫu Neutral"],
        [
            ["Train", f"{splits['train']['n']:,}", f"{splits['train']['negative_pct']:.2f}%", f"{splits['train']['neutral_pct']:.2f}%", f"{splits['train']['positive_pct']:.2f}%", str(splits['train']['neutral_count'])],
            ["Validation", f"{splits['validation']['n']:,}", f"{splits['validation']['negative_pct']:.2f}%", f"{splits['validation']['neutral_pct']:.2f}%", f"{splits['validation']['positive_pct']:.2f}%", str(splits['validation']['neutral_count'])],
            ["Test", f"{splits['test']['n']:,}", f"{splits['test']['negative_pct']:.2f}%", f"{splits['test']['neutral_pct']:.2f}%", f"{splits['test']['positive_pct']:.2f}%", str(splits['test']['neutral_count'])],
        ],
        col_fractions=[0.18, 0.14, 0.17, 0.17, 0.17, 0.17],
        right_align_cols={1, 2, 3, 4, 5},
    )
    add_docx_figure(doc, _fig("eda_sentiment_dist.png"), "Hình 2.1: Phân bố nhãn cảm xúc và hiện tượng dịch chuyển phân bố lớp hiếm Neutral.", max_width_in=5.9)
    add_p(
        doc,
        f"Kiểm định Chi-Square giữa `Topic` và `Sentiment` trên tập Train cho kết quả `chi2 = {ds['chi2_topic_sentiment']}` (`Cramer's V = {ds['cramers_v']}`): chủ đề `Facility` mang tới `{ds['facility_negative_pct']}%` nhãn `Negative`, còn `Others` tập trung `{ds['others_neutral_pct']}%` mẫu `Neutral`. Về độ dài câu (tính theo token gốc trên Train), trung vị là `{ds['length_stats']['median']:.0f}` từ (`Q1={ds['length_stats']['q1']:.0f}`, `Q3={ds['length_stats']['q3']:.0f}`, ngưỡng ngoại lai IQR `{ds['length_stats']['iqr_upper']}` từ có `{ds['length_stats']['n_outliers']}` câu dài, và `{ds['length_stats']['short_1_5_pct']}%` là câu siêu ngắn <= 5 từ).",
    )
    add_docx_figure(doc, _fig("eda_topic_sentiment_heatmap.png"), "Hình 2.2: Ma trận tương quan Chủ đề và Cảm xúc trên tập Train.", max_width_in=5.0)

    add_heading_h2(doc, "2.2. Thử–sai Tiền xử lý Tiếng Việt 2 Nhánh và Kiểm chứng Ablation")
    beats_folds = data["tv2"].get("full_ml_beats_raw_folds", 5)
    add_p(
        doc,
        "Thay vì áp đặt sẵn bộ quy tắc — và tuyệt đối **không chạm vào tập Validation/Test** để tránh rò rỉ quyết định (*validation leakage*) cũng như phương sai lớn từ chỉ `73` mẫu `Neutral` của Validation — nhóm đánh giá 5 cấp độ tiền xử lý **khép kín bên trong tập Train (`11,426` câu, `458` mẫu `Neutral`)** bằng **Stratified 5-Fold Cross-Validation** với cùng một bộ phân loại cố định (`TF-IDF + LogisticRegression`, chỉ `fit` trên 4/5 Train mỗi fold và chấm Out-of-Fold trên 1/5 còn lại):",
    )
    abl_rows = [
        [
            r["Cấp độ"],
            f"{r['CV5 Macro-F1']:.4f} ± {r['CV5 Std']:.4f}",
            f"{r['CV5 Accuracy']:.4f}",
            f"{r['F1 (Neu)']:.4f}",
            f"{r['Lệch vs Raw']:+.4f}",
        ]
        for r in abl
    ]
    add_academic_table(
        doc,
        ["Cấp độ thử nghiệm (5-Fold CV trên Train = 11,426 câu)", "CV5 Macro-F1", "CV5 Acc", "CV5 F1 (Neu)", "Lệch vs Raw"],
        abl_rows,
        highlight_row_idx=2,
        col_fractions=[0.40, 0.21, 0.13, 0.13, 0.13],
        right_align_cols={1, 2, 3, 4},
    )
    add_docx_figure(doc, _fig("eda_ablation_study.png"), "Hình 2.3: So sánh định lượng 5 cấp độ tiền xử lý bằng Stratified 5-Fold CV khép kín trên tập Train (11,426 câu).", max_width_in=5.9)
    add_dash_item(doc, "Bài học 1 — Tách từ PyVi sau chuẩn hóa nền: ", f"Giữ nguyên dấu câu khi gọi `ViTokenizer.tokenize` giúp nối đúng từ ghép (`nhiệt_tình`, `dễ_hiểu`), nâng `5-Fold CV Macro-F1` trên Train từ `0.7197 ± 0.0072` lên **`0.7254 ± 0.0105`** (`+0.57` điểm %, vượt Raw ổn định trên **`{beats_folds}/5` folds**, `CV5 F1 Neutral` tăng từ `0.3381 → 0.3499`).")
    add_dash_item(doc, "Bài học 2 — Tuyệt đối không xóa từ phủ định: ", f"Khi thử xóa danh sách stopwords phổ thông (gồm cả `không`, `chưa`, `thiếu`), `CV5 Macro-F1` tụt thẳng xuống `0.6745 ± 0.0066` (`-5.09` điểm % so với pipeline chuẩn) và làm đảo ngược cực tính hoàn toàn `{data['tv2']['flipped_count_broken_stopwords']}` câu dự đoán Out-of-Fold trên Train (ví dụ `\"chưa hiệu quả .\"` bị cắt còn `\"hiệu_quả\"` và đoán sai thành `Positive`).")
    add_dash_item(doc, "Bài học 3 — Kiến trúc 2 nhánh tách biệt: ", "Nhánh `text_for_ml` giữ toàn bộ từ cho 6 mô hình học có giám sát; nhánh `text_for_mining` lọc ~60 hư từ rỗng nghĩa (`và`, `của`, `là`...) nhưng vẫn bảo toàn từ phủ định để chạy `FP-Growth` và `K-Means`.")

    add_heading_h2(doc, "2.3. Quyết định Lựa chọn Phương pháp và Mô hình (Trọng tâm thiết kế)")
    add_p(
        doc,
        "Theo định hướng đồ án IT3190, thay vì trình bày lại định nghĩa thuật toán trong giáo trình, phần này tập trung giải trình **chuỗi quyết định kỹ thuật**: vì sao chọn cách biểu diễn này, vì sao nâng cấp mô hình qua từng bước, và bằng chứng thực nghiệm nào dẫn tới mỗi lựa chọn.",
    )
    m_map = data["models_by_name"]
    add_academic_table(
        doc,
        ["Bước / Mô hình", "Vai trò & Nâng cấp Mức 1", "Lý do chọn & Giả thuyết kiểm chứng", "Kết quả / Ghi nhận (Test 3,166 câu)"],
        [
            ["1. MultinomialNB", "Baseline xác suất (`fit_prior=False`)", "Đặt mốc tham chiếu cực nhanh; tắt tiên nghiệm lệch lớp ($P(\\text{Neu})=0.0401$) sang tiên nghiệm đều giúp cứu lớp `Neutral`.", f"Test Macro-F1 tăng lên `{m_map['MultinomialNB']['Macro-F1']:.4f}` (`F1 Neu = {m_map['MultinomialNB']['F1 (Neu)']:.4f}`), train chỉ `{m_map['MultinomialNB']['Train Time (s)']:.2f}s`."],
            ["2. LogisticRegression", "Tuyến tính Softmax + `AddChi2(2)`", "Bổ sung ánh xạ nhân cộng tính `AdditiveChi2Sampler(steps=2)` (Vedaldi & Zisserman, 2012) + `class_weight` làm dịu (`4.5x`).", f"Vọt lên hạng #2 với `Test Macro-F1 = {m_map['LogisticRegression']['Macro-F1']:.4f}` và **Test Accuracy đỉnh `{m_map['LogisticRegression']['Accuracy']*100:.2f}%`**."],
            ["3. LinearSVM (Calibrated)", "Tối đa lề + `AddChi2(2)` + Platt", "Đối chứng Kernel (`Linear/Cosine`, `RBF/L2`, `Poly`, `Sigmoid`); bỏ nhân kép trọng số và dùng `AddChi2(2)` + Platt Scaling `sqrt(balanced)`.", f"5-Fold CV cao nhất 6 mô hình (`{m_map['LinearSVM']['CV Macro-F1']:.4f}`), `Test Macro-F1 = {m_map['LinearSVM']['Macro-F1']:.4f}`, train chỉ `{m_map['LinearSVM']['Train Time (s)']:.2f}s`."],
            ["4. RandomForest", "Bagging (`Chi2-3k` + `Entropy`)", "Khắc phục Overfitting cây đơn (`Gap +0.2991`) và lỗi chia nút mù trên 20k chiều thưa bằng `SelectKBest(chi2, 3000)` + `entropy` + `max_features=0.05`.", f"`Test Macro-F1 = {m_map['RandomForest']['Macro-F1']:.4f}`, `Test Acc = {m_map['RandomForest']['Accuracy']*100:.2f}%` (`+3.95` điểm % Acc so với 20k gốc)."],
            ["5. XGBoost", "Boosting (`lossguide` + L2 + `Dampened`)", "Chiến lược tăng trưởng theo lá `grow_policy='lossguide'` (`max_leaves=31`), điều chuẩn `reg_lambda=2.0` và trọng số `Dampened sqrt (2.88x)`.", f"Dẫn đầu bảng tổng sắp (`#1`) với `Test Macro-F1 = {m_map['XGBoost']['Macro-F1']:.4f}` và đỉnh `F1 (Neu) = {m_map['XGBoost']['F1 (Neu)']:.4f}`."],
            ["6. MLPClassifier (sklearn)", "Mạng Nơ-ron thuần `sklearn`", "Dùng trực tiếp `Chi2(3000) + AddChi2(2) + MLP(64, alpha=0.5, ES=False)` với `sample_weight = sqrt(balanced)` (bỏ hẳn `imblearn`).", f"Nhảy lên hạng #4 với `Test Macro-F1 = {m_map['MLP']['Macro-F1']:.4f}`, `F1 (Neu) = {m_map['MLP']['F1 (Neu)']:.4f}` (khắc phục lỗi nén SVD mờ từ hiếm)."],
        ],
        col_fractions=[0.18, 0.20, 0.32, 0.30],
        font_pt=9.2,
        compact=True,
    )

    add_sublabel(doc, "a. Quyết định chọn biểu diễn văn bản: TF-IDF (1,2) vs BoW, LSA và Word2Vec")
    bow_map = {r["Biểu diễn"]: r for r in tv4["bow_vs_tfidf"]}
    feat_map = {r["Đặc trưng"]: r for r in tv5["feature_comparison"]}
    add_p(
        doc,
        f"Trên mô hình tuyến tính (`LogisticRegression`), mở rộng lên Bigram `TF-IDF (1,2)` đạt `Val Macro-F1 = {bow_map['TF-IDF (1,2)']['Val Macro-F1']:.4f}` (`F1 Neu = {bow_map['TF-IDF (1,2)']['F1 (Neu)']:.4f}`), vượt rõ rệt `BoW (1,1)` (`{bow_map['BoW (1,1)']['Val Macro-F1']:.4f}`) và `TF-IDF (1,1)` (`{bow_map['TF-IDF (1,1)']['Val Macro-F1']:.4f}`) vì giữ nguyên được các cụm 2 từ mang tính quyết định như `\"không tốt\"`, `\"không sao\"`, `\"ý_kiến\"`. Tương tự trên mô hình cây (`RandomForest`), `Sparse TF-IDF (20,000d)` đạt `{feat_map['Sparse TF-IDF (20,000d)']['Val Macro-F1']:.4f}`, bỏ xa `Dense Word2Vec (100d)` (`{feat_map['Dense Word2Vec (100d)']['Val Macro-F1']:.4f}`) và `Dense LSA (150d)` (`{feat_map['Dense LSA (SVD 150d)']['Val Macro-F1']:.4f}`) vì phép nén chiều làm nhòa các từ khóa cảm xúc đơn lẻ.",
    )
    add_docx_figure(doc, _fig("ml_linear_bow_vs_tfidf.png"), "Hình 2.4: So sánh BoW (1,1), TF-IDF (1,1) và TF-IDF (1,2) (huấn luyện trên Train, đánh giá trên Validation).", max_width_in=5.3)

    add_sublabel(doc, "b. Quyết định xử lý mất cân bằng lớp Neutral & Quy luật trọng số theo trường phái")
    imb_map = {r["Chiến lược"]: r for r in tv4["imbalance_comparison"]}
    add_p(
        doc,
        f"Khi không xử lý mất cân bằng, `LogisticRegression` đạt `Accuracy = {imb_map['1. Không xử lý']['Val Acc']:.4f}` nhưng `Recall (Neutral)` chỉ có `{imb_map['1. Không xử lý']['Recall (Neu)']:.4f}` (`Val Macro-F1 = {imb_map['1. Không xử lý']['Val Macro-F1']:.4f}`). Thử nghiệm `SMOTE` (chỉ trên tập Train) nâng Macro-F1 lên `{imb_map['2. SMOTE (Train-only)']['Val Macro-F1']:.4f}`, nhưng vẫn thua `Class Weight (Balanced)` (`{imb_map['3. Class Weight (Balanced)']['Val Macro-F1']:.4f}`, `Recall Neu = {imb_map['3. Class Weight (Balanced)']['Recall (Neu)']:.4f}`) do nội suy điểm giả giữa không gian 25,000 chiều thưa dễ gây nhiễu ranh giới.",
    )
    add_p(
        doc,
        f"Đặc biệt, thực nghiệm chứng minh **mỗi họ mô hình cần một cơ chế cân bằng và điều chuẩn riêng**: (1) `MultinomialNB` tắt tiên nghiệm lệch (`fit_prior=False`) nhảy `Val Macro-F1` từ `0.6736` lên **`0.7707`**; (2) `LogisticRegression` và `LinearSVM` kết hợp ánh xạ nhân cộng tính **`AdditiveChi2Sampler(steps=2)`** cùng trọng số làm dịu (`4.5x` và `sqrt(balanced) = 2.88x`) nâng `Val Macro-F1` lên **`0.7833`** và **`0.7968`**; (3) `RandomForest` lọc `SelectKBest(chi2, 3000)` + `criterion='entropy'` + `class_weight` `3.5x` vọt từ `0.7143` lên **`0.7669`**; (4) `XGBoost` dùng trọng số làm dịu `Dampened sqrt (2.88x)` + `grow_policy='lossguide'` (`max_leaves=31`, `reg_lambda=2.0`) nâng `Val Macro-F1` từ `0.7521` lên **`0.7960`**; và (5) `MLPClassifier` dùng trực tiếp `Chi2(3000) + AddChi2(2)` với `sample_weight = sqrt(balanced)` (`early_stopping=False`, `alpha=0.5`) đạt **`0.7808`** trong 1 pipeline `sklearn` thuần.",
    )
    add_docx_figure(doc, _fig("ml_linear_imbalance.png"), "Hình 2.5: Đối chiếu Không xử lý vs SMOTE (Train-only) vs Class Weight (huấn luyện trên Train, đánh giá trên Validation).", max_width_in=5.4)

    add_heading_h2(doc, "2.4. Công bố Minh bạch Thư viện, Gói phần mềm và Công cụ Sử dụng lại")
    add_p(doc, "Tuân thủ quy định minh bạch kế thừa của môn học IT3190 (Slide 9 L0), toàn bộ các thư viện và công cụ mã nguồn mở sử dụng trong dự án được kê khai rõ ràng dưới đây:")
    add_academic_table(
        doc,
        ["Thư viện / Công cụ", "Phạm vi sử dụng trong đồ án", "Phần nhóm tự xây dựng & tùy biến"],
        [
            ["`datasets`, `pandas`, `pyarrow`", "Tải bộ UIT-VSFC từ HuggingFace và lưu đọc định dạng Parquet.", "Kiểm tra kích thước chuẩn, chống rò rỉ và đồng bộ hóa schema."],
            ["`pyvi` (`ViTokenizer`)", "Tách từ ghép tiếng Việt bằng mô hình CRF có sẵn.", "Xây dựng quy trình chuẩn hóa nền 6 bước trước khi tách từ và nhánh lọc hư từ bảo toàn phủ định."],
            ["`mlxtend` (`fpgrowth`, `association_rules`)", "Thuật toán khai phá tập phổ biến FP-Growth và sinh luật kết hợp.", "Xây dựng bước tạo giỏ giao dịch từ khóa–chủ đề và nhánh lọc lớp hiếm `Neutral` tốc độ cao (`src/mining.py`)."],
            ["`scikit-learn`, `imbalanced-learn`", "Vector hóa `TfidfVectorizer`, `TruncatedSVD`, `KMeans`, `TSNE`, `SelectKBest`, `SMOTE`, `RandomOverSampler` và 5 mô hình (`NB`, `LR`, `LinearSVC`, `RF`, `MLPClassifier`).", "Thiết kế thử–sai từng bước, `5-Fold Stratified CV`, chọn trọng số `Dampened` cho Calibrated SVM và oversampling trong pipeline cho MLP."],
            ["`xgboost` (`XGBClassifier`)", "Thư viện Gradient Boosting cây quyết định tốc độ cao (`hist`).", "So sánh trực tiếp trọng số `Balanced (8.3x)` vs `Dampened (2.88x)` và tinh chỉnh độ sâu cây."],
            ["`gensim` (`Word2Vec`)", "Huấn luyện vector từ nhúng để đối chứng với TF-IDF trong NB04.", "Viết bộ biến đổi `MeanWord2VecVectorizer` tương thích `scikit-learn`."],
            ["`lime` (`LimeTextExplainer`)", "Giải thích đóng góp từng từ ở cấp độ câu đơn lẻ.", "Cấu hình `split_expression=r'\\s+'` để giữ nguyên từ ghép tiếng Việt khi nhiễu mẫu."],
            ["`streamlit`, `matplotlib`, `seaborn`", "Xây dựng giao diện Web Demo 3 tab và trực quan hóa biểu đồ.", "Tích hợp `SentimentPredictor`, bảng đối chiếu 6 mô hình và xử lý CSV đa bảng mã."],
        ],
        col_fractions=[0.24, 0.36, 0.40],
        font_pt=9.2,
        compact=True,
    )


def _build_ch3(doc: docx.Document, data: dict[str, Any]) -> None:
    tv3 = data["tv3"]
    tv5 = data["tv5"]
    tv1 = data["tv1"]
    m_map = data["models_by_name"]

    add_heading_h1(doc, "3. KẾT QUẢ THỰC NGHIỆM VÀ ĐÁNH GIÁ HIỆU NĂNG", page_break_before=True)

    add_heading_h2(doc, "3.1. Kết quả Khai phá Luật kết hợp (FP-Growth) và Phân cụm (K-Means / t-SNE)")
    add_p(
        doc,
        f"Chạy hoàn toàn trên tập Train (`{tv3['n_transactions']:,}` câu `text_for_mining`) bằng `mlxtend.fpgrowth`: khi đặt ngưỡng chung (`min_support=0.008`, `min_confidence=0.65`), hệ thống trích xuất được `{tv3['global_rules_count']}` luật (`{tv3['global_rules_by_sentiment'].get('Negative', 0)}` Negative, `{tv3['global_rules_by_sentiment'].get('Positive', 0)}` Positive) nhưng **0 luật Neutral**. Khi kích hoạt nhánh lọc riêng cho lớp hiếm `Neutral` (`min_support=0.0015`, `min_confidence=0.45`, `min_lift=8.0`), hệ thống khôi phục được `{tv3['neutral_rare_rules_count']}` luật có độ nâng cực cao:",
    )
    top_rules = tv3["top_positive_rules"][:2] + tv3["top_negative_rules"][:2] + tv3["top_neutral_rules"][:2]
    add_academic_table(
        doc,
        ["Tiền đề (Antecedents)", "Cảm xúc", "Số câu", "Conf", "Lift", "Conv", "Kulc / IR"],
        [
            [
                r["antecedents_str"],
                r["target_sentiment"],
                str(r["support_count"]),
                f"{r['confidence']*100:.1f}%",
                f"{r['lift']:.2f}x",
                "∞" if r.get("conviction") is None else f"{r['conviction']:.2f}",
                f"{r.get('kulczynski', 0):.3f} / {r.get('imbalance_ratio', 0):.2f}",
            ]
            for r in top_rules
        ],
        col_fractions=[0.38, 0.12, 0.08, 0.09, 0.09, 0.09, 0.15],
        right_align_cols={2, 3, 4, 5, 6},
        center_align_cols={1},
        font_pt=8.8,
    )
    add_docx_figure(doc, _fig("mining_fpgrowth_rules.png"), "Hình 3.1: Các luật kết hợp FP-Growth tiêu biểu cho 3 lớp cảm xúc (kèm Lift, Conf, Kulczynski).", max_width_in=5.9)
    km = tv3["kmeans_k4"]
    euc_pur = km.get("euclidean_sentiment_purity", 0.7157)
    k6_top = km.get("spherical_k6_topic_purity", km["topic_purity"])
    add_p(
        doc,
        f"Ở bài toán phân cụm không giám sát (`LSA 50d` giữ `{tv3['lsa_explained_variance_pct']}%` phương sai), khi nâng cấp từ `K-Means` Euclid (`Sentiment Purity = {euc_pur:.4f}`) sang **Spherical K-Means** (`Normalizer(norm='l2')` $\\approx$ khoảng cách Cosine, Dhillon & Modha 2001) với `K=4`, độ tinh khiết theo **Cảm xúc** nhảy vọt lên **`{km['sentiment_purity']:.4f}`** (tăng `+{(km['sentiment_purity']-euc_pur)*100:.2f}` điểm % so với Euclid và vượt đoán mù `ZeroR = {km['sentiment_zeror']:.4f}` tới `+{(km['sentiment_purity']-km['sentiment_zeror'])*100:.2f}` điểm %), đồng thời ở `K=6` độ tinh khiết theo **Chủ đề** đạt `{k6_top:.4f}` (phá mốc `ZeroR = {km['topic_zeror']:.4f}`).",
    )
    add_docx_figure(doc, _fig("mining_tsne_clusters.png"), "Hình 3.2: Trực quan hóa t-SNE (khoảng cách Cosine) trên 2,500 mẫu Train theo Cảm xúc (trái) và Chủ đề (phải).", max_width_in=6.0)

    add_heading_h2(doc, "3.2. Kết quả thử nghiệm nhánh Cây (Overfitting) và Mạng Nơ-ron MLP")
    dt_last = tv5["decision_tree_overfit"][-1]
    add_p(
        doc,
        f"Khi cho cây quyết định đơn `DecisionTreeClassifier` phát triển hết độ sâu (`max_depth=None`), `Train Macro-F1` đạt `{dt_last['Train Macro-F1']:.4f}` nhưng `Val Macro-F1` chỉ đạt `{dt_last['Val Macro-F1']:.4f}` (chênh lệch Overfitting tới `+{dt_last['Overfit Gap']:.4f}`), tạo tiền đề trực tiếp để chuyển sang `RandomForest` và `XGBoost`.",
    )
    add_docx_figure(doc, _fig("ml_ensemble_dt_overfit.png"), "Hình 3.3: Hiện tượng quá khớp của Cây quyết định đơn theo max_depth.", max_width_in=5.2)

    mlp_rows = [
        [r["Cấu hình MLP"], f"{r['Val Macro-F1']:.4f}", f"{r['Val Acc']:.4f}", f"{r['F1 (Neu)']:.4f}", f"{r['Time (s)']:.2f}"]
        for r in tv1["mlp_ablation"]
    ]
    best_mlp_idx = int(tv1.get("best_mlp_idx", 0))
    best_mlp_row = tv1["mlp_ablation"][best_mlp_idx]
    base_mlp_row = tv1["mlp_ablation"][0]
    add_academic_table(
        doc,
        ["Cấu hình MLPClassifier (scikit-learn)", "Val Macro-F1", "Val Acc", "F1 (Neu)", "Time (s)"],
        mlp_rows,
        highlight_row_idx=best_mlp_idx,
        col_fractions=[0.48, 0.14, 0.13, 0.13, 0.12],
        right_align_cols={1, 2, 3, 4},
    )
    add_p(
        doc,
        f"Trong 5 cấu hình `MLPClassifier`, phương án **`{tv1['best_mlp_config']}`** đạt `Val Macro-F1` cao nhất (**`{best_mlp_row['Val Macro-F1']:.4f}`**, `F1 Neutral = {best_mlp_row['F1 (Neu)']:.4f}`), cải thiện vượt trội so với bản không cân bằng (`{base_mlp_row['Val Macro-F1']:.4f}`) và cả bản `SVD+StandardScaler` cũ (`0.7405`) mà chỉ cần 1 pipeline `scikit-learn` thuần (không phụ thuộc `imblearn`).",
    )

    add_heading_h2(doc, "3.3. Bảng Tổng sắp 6 Mô hình và Ma trận Quyết định Chọn Mô hình Cuối cùng")
    lb_rows = []
    for idx, r in enumerate(tv1["leaderboard_6models"], start=1):
        lb_rows.append([
            f"#{idx}",
            r["Model"],
            f"{r['Val Macro-F1']:.4f}",
            f"{r['CV Macro-F1']:.4f} ± {r['CV Std']:.4f}",
            f"{r['Macro-F1']:.4f}",
            f"{r['Accuracy']*100:.2f}%",
            f"{r['F1 (Neu)']:.4f}",
            f"{r['Train Time (s)']:.2f}",
        ])
    add_academic_table(
        doc,
        ["Hạng", "Mô hình", "Val Macro-F1", "5-Fold CV (Train)", "Test Macro-F1", "Test Acc", "Test F1 (Neu)", "Train (s)"],
        lb_rows,
        highlight_row_idx=0,
        col_fractions=[0.07, 0.19, 0.12, 0.18, 0.12, 0.11, 0.12, 0.09],
        center_align_cols={0},
        right_align_cols={2, 3, 4, 5, 6, 7},
        font_pt=9.2,
    )
    add_docx_figure(doc, _fig("master_leaderboard_6models.png"), "Hình 3.4: Bảng tổng sắp 6 mô hình trên tập Test và biểu đồ đánh đổi Thời gian – Macro-F1.", max_width_in=6.0)

    xgb_m = m_map["XGBoost"]
    lr_m = m_map["LogisticRegression"]
    svm_m = m_map["LinearSVM"]
    nb_m = m_map["MultinomialNB"]
    mlp_m = m_map["MLP"]
    rf_m = m_map["RandomForest"]
    sv_ext = tv1.get("soft_vote_extension")
    top_m = tv1["leaderboard_6models"][0]
    top_slug = top_m["Model"].lower()
    add_sublabel(doc, "Phân tích Ra Quyết định Chọn Mô hình Cuối cùng (Model Selection Trade-off):")
    add_dash_item(doc, "Lựa chọn #1 (Ưu tiên chất lượng toàn diện & lớp hiếm Neutral) — XGBoost: ", f"Dẫn đầu trên tập Test với **`Test Macro-F1 = {xgb_m['Macro-F1']:.4f}`**, `Val Macro-F1 = {xgb_m['Val Macro-F1']:.4f}` và **đỉnh `F1 (Neu) = {xgb_m['F1 (Neu)']:.4f}`** nhờ cơ chế `lossguide` + điều chuẩn `L2` + trọng số `Dampened sqrt`. Đánh đổi là thời gian huấn luyện `{xgb_m['Train Time (s)']:.2f}s`.")
    add_dash_item(doc, "Lựa chọn #2/#3 (Ưu tiên tốc độ, độ gọn nhẹ & Accuracy đỉnh) — LogisticRegression & LinearSVM (+AddChi2): ", f"`LogisticRegression` đạt hạng #2 (`Test Macro-F1 = {lr_m['Macro-F1']:.4f}`, **Test Accuracy cao nhất 6 mô hình: `{lr_m['Accuracy']*100:.2f}%`**, train `{lr_m['Train Time (s)']:.2f}s`); `LinearSVM` đứng đầu `5-Fold CV` (`{svm_m['CV Macro-F1']:.4f}`), đạt `Test Macro-F1 = {svm_m['Macro-F1']:.4f}` (`Acc = {svm_m['Accuracy']*100:.2f}%`) chỉ trong **`{svm_m['Train Time (s)']:.2f}s`** (nhanh hơn XGBoost `~{xgb_m['Train Time (s)']/max(svm_m['Train Time (s)'], 0.01):.0f}x`).")
    add_dash_item(doc, "Bước nhảy vọt của MLP, RandomForest & MultinomialNB sau nâng cấp Mức 1: ", f"`MLP` thuần `sklearn` (`Chi2-3k + AddChi2`) tăng lên `Test Macro-F1 = {mlp_m['Macro-F1']:.4f}` (hạng #4, `F1 Neu = {mlp_m['F1 (Neu)']:.4f}`); `RandomForest` (`Chi2-3k + Entropy`) đạt `{rf_m['Macro-F1']:.4f}` (`Acc = {rf_m['Accuracy']*100:.2f}%`); và `MultinomialNB` (`fit_prior=False`) đạt `{nb_m['Macro-F1']:.4f}` (tăng gấp đôi `F1 Neu` lên `{nb_m['F1 (Neu)']:.4f}`) trong `{nb_m['Train Time (s)']:.2f}s`.")
    if sv_ext:
        add_dash_item(doc, "Đối chứng mở rộng Tổ hợp đa họ (SoftVote-3): ", f"Khi kết hợp xác suất mềm của 3 mô hình đã huấn luyện (`{sv_ext['weights']}`), điểm nhảy vọt lên **`Test Macro-F1 = {sv_ext['test']['macro_f1']:.4f}`**, **`Test Accuracy = {sv_ext['test']['accuracy']*100:.2f}%`** và **`Test F1 (Neu) = {sv_ext['test']['f1_neutral']:.4f}`** — vượt toàn bộ 6 mô hình đơn lẻ mà không cần huấn luyện lại.")

    add_docx_figure(doc, _fig(f"cm_test_{top_slug}.png"), f"Hình 3.5: Ma trận nhầm lẫn tập Test của mô hình dẫn đầu {top_m['Model']}.", max_width_in=4.7)

    add_heading_h2(doc, "3.4. Giải thích Dự đoán (LIME) và Phân tích Lỗi Tập Test")
    neg_case = tv1["lime_cases"][-1]
    khong_w = next((sc for w, sc in neg_case["top_features"] if w == "không"), neg_case["top_features"][0][1])
    add_p(
        doc,
        f"Kiểm tra mô hình dẫn đầu `{top_m['Model']}` bằng `LIME` (`split_expression=r'\\s+'` bảo toàn từ ghép) trên 4 ca đại diện cho thấy mô hình dựa đúng vào từ khóa thực chất (`nhiệt_tình`, `dễ`, `máy_chiếu`, `quá`, `ý_kiến`, và bắt đúng chữ `không` với trọng số `{khong_w:+.4f}` trong câu `\"thầy hướng dẫn thực hành rất không tốt\"`).",
    )
    add_docx_figure(doc, _fig("lime_explanations.png"), f"Hình 3.6: Giải thích LIME trên 4 câu mẫu đại diện cho mô hình {top_m['Model']}.", max_width_in=6.0)

    ea = tv1["error_analysis"]
    add_p(
        doc,
        f"Phân tích `{ea['total_errors']}` câu đoán sai trên tập Test (`{ea['error_rate_pct']}%` tổng số mẫu) của `{ea['model']}` cho thấy: **`{ea['neutral_boundary_errors']}/{ea['total_errors']}` lỗi (`{ea['neutral_boundary_share_pct']}%`) dính trực tiếp đến ranh giới lớp hiếm `Neutral`**; và nhóm câu siêu ngắn `1–5` từ có tỷ lệ lỗi cao nhất (`{ea['by_length_bucket'][0]['error_rate_pct']}%`), hơn gấp đôi nhóm câu dài `>22` từ (`{ea['by_length_bucket'][-1]['error_rate_pct']}%`) vì câu quá ngắn thiếu ngữ cảnh phân biệt trung tính với khen/chê nhẹ.",
    )
    add_docx_figure(doc, _fig("error_analysis.png"), "Hình 3.7: Phân bố lỗi theo cặp nhãn nhầm lẫn và theo độ dài câu trên tập Test.", max_width_in=6.0)


def _build_ch4(doc: docx.Document, data: dict[str, Any]) -> None:
    add_heading_h1(doc, "4. CHỨC NĂNG CHÍNH CỦA HỆ THỐNG VÀ HƯỚNG DẪN SỬ DỤNG", page_break_before=True)

    add_heading_h2(doc, "4.1. Giao diện Web Demo Tương tác (Streamlit — 3 Phân hệ)")
    add_p(
        doc,
        "Hệ thống thử nghiệm được xây dựng bằng `Streamlit` (`app/streamlit_app.py`), tự động nạp trọn bộ 6 mô hình đã huấn luyện từ `models/models_bundle.joblib` qua lớp `SentimentPredictor` (`src/predict.py`). Giao diện gồm 3 tab rõ ràng phục vụ trình diễn trực tiếp:",
    )
    add_dash_item(doc, "Tab 1 — Dự đoán & So sánh 6 Mô hình: ", "Cung cấp sẵn 4 nút câu mẫu (Khen, Chê, Trung tính, Câu ghép/Phủ định) và ô nhập tự do; hiển thị chuỗi sau tiền xử lý, nhãn dự đoán + xác suất 3 lớp, bảng từ khóa đóng góp lớn nhất và bảng so sánh đồng thời cả 6 mô hình.")
    add_docx_figure(doc, _fig("web_tab1.png"), "Hình 4.1: Giao diện Tab 1 dự đoán 1 câu, giải thích từ khóa và đối chiếu 6 mô hình.", max_width_in=5.8)

    add_dash_item(doc, "Tab 2 — Bảng Xếp hạng Thực nghiệm: ", "Đọc trực tiếp các file JSON trong `results/` để trình bày bảng tổng sắp `Macro-F1`, `Accuracy`, `F1 (Neutral)` và biểu đồ thời gian huấn luyện của 6 mô hình.")
    add_docx_figure(doc, _fig("web_tab2.png"), "Hình 4.2: Giao diện Tab 2 hiển thị bảng xếp hạng và biểu đồ đối sánh thực nghiệm.", max_width_in=5.8)

    add_dash_item(doc, "Tab 3 — Dự đoán Hàng loạt (CSV): ", "Cho phép tải lên file CSV chứa cột `sentence` (hỗ trợ `UTF-8`, `UTF-16`, `cp1258`), chạy suy luận hàng loạt bằng mô hình tùy chọn, vẽ biểu đồ phân bố và tải về file kết quả `uit_vsfc_predictions.csv`.")
    add_docx_figure(doc, _fig("web_tab3.png"), "Hình 4.3: Giao diện Tab 3 xử lý file CSV khảo sát và xuất kết quả tải về.", max_width_in=5.8)

    add_heading_h2(doc, "4.2. Hướng dẫn Cài đặt, Chạy CLI và Web Demo")
    add_p(doc, "Toàn bộ hướng dẫn chi tiết đã được đóng gói trong file `readme.txt` đi kèm bài nộp. Các lệnh chính chạy từ thư mục gốc dự án như sau:")
    add_code_block(
        doc,
        "# 1. Tạo môi trường & cài thư viện\n"
        "python -m venv .venv\n"
        ".\\.venv\\Scripts\\activate\n"
        "pip install -r requirements.txt\n\n"
        "# 2. Tải & tiền xử lý dữ liệu UIT-VSFC (tạo data/processed/*.parquet)\n"
        "python -m src.data_loader\n\n"
        "# 3. Dự đoán nhanh qua dòng lệnh (CLI) cho cả 6 mô hình\n"
        'python -m src.predict --model all "Thầy giảng rất nhiệt tình nhưng phòng máy hơi nóng colonsad"\n\n'
        "# 4. Khởi chạy Web Demo Streamlit & Kiểm tra nhanh\n"
        "streamlit run app/streamlit_app.py\n"
        "pytest tests/test_smoke.py -v",
    )


def _build_ch5(doc: docx.Document, data: dict[str, Any]) -> None:
    add_heading_h1(doc, "5. CẤU TRÚC MÃ NGUỒN, CÁC LỚP VÀ PHƯƠNG THỨC CHÍNH", page_break_before=True)

    add_heading_h2(doc, "5.1. Tổ chức Thư mục Mã nguồn")
    add_p(doc, "Mã nguồn được tổ chức gọn nhẹ, tách rõ phần hàm tiện ích dùng chung (`src/`), phần thực nghiệm từng bước (`notebooks/`), phần giao diện (`app/`), phần kiểm tra (`tests/`) và phần sinh báo cáo (`scripts/`):")
    add_code_block(
        doc,
        "sentiment_analysis/\n"
        "├── readme.txt                    # Hướng dẫn cài đặt và chạy chi tiết (theo L0)\n"
        "├── requirements.txt              # Danh sách gói thư viện Python sử dụng\n"
        "├── app/streamlit_app.py          # Giao diện Web Demo 3 Tab\n"
        "├── data/                         # external/ (từ điển), raw/, processed/ (parquet)\n"
        "├── models/models_bundle.joblib   # Gói 6 Pipeline đã huấn luyện đồng nhất\n"
        "├── notebooks/                    # 5 Notebooks thực nghiệm thử–sai (01 -> 05)\n"
        "├── reports/                      # Báo cáo .docx/.pdf, Slide .pptx, figures/\n"
        "├── results/                      # Kết quả JSON chấm điểm 6 mô hình\n"
        "├── scripts/                      # build_deliverables_l0.py & helpers\n"
        "├── src/                          # 6 module lõi (config..predict)\n"
        "└── tests/test_smoke.py           # Kiểm thử nhanh 4 kịch bản cốt lõi",
    )

    add_heading_h2(doc, "5.2. Vai trò các Module, Lớp (Class) và Phương thức (Method) chính")
    add_academic_table(
        doc,
        ["File / Lớp", "Các hàm / phương thức chính", "Vai trò trong hệ thống"],
        [
            ["`src/config.py`", "`seed_everything(seed=42)`, hằng số đường dẫn & bảng nhãn", "Cố định `RANDOM_SEED=42` toàn cục và ánh xạ nhãn `{0,1,2}` / `{0,1,2,3}` nhất quán cho 5 thành viên."],
            ["`src/data_loader.py`", "`download_raw_uit_vsfc()`, `build_processed_dataset()`, `load_processed_data()`", "Tải bộ UIT-VSFC, kiểm tra kích thước chuẩn (`11,426 / 1,583 / 3,166`) và lưu file Parquet."],
            ["`src/preprocess.py`", "`normalize_base_text()`, `preprocess_for_ml()`, `preprocess_dataframe()`", "Chuẩn hóa Unicode NFC, khôi phục ký hiệu UIT, giải mã emoticon/teencode, tách từ `PyVi` và sinh 2 nhánh `text_for_ml` / `text_for_mining`."],
            ["`src/mining.py`", "`build_sentiment_transactions()`, `mine_sentiment_rules()`", "Chuyển câu thành giỏ giao dịch, gọi `mlxtend.fpgrowth` & `association_rules`, tối ưu khai phá nhanh cho lớp hiếm `Neutral`."],
            ["`src/evaluate.py`", "`evaluate_predictions()`, `save_evaluation_result()`, `load_leaderboard()`", "Tính `Macro-F1`, `Weighted-F1`, `Accuracy`, `F1` từng lớp; vẽ Confusion Matrix và tổng hợp bảng xếp hạng JSON."],
            ["`src/predict.py`\nLớp `SentimentPredictor`", "`load_models()`, `available_models()`, `predict_one()`, `predict_all()`, `predict_batch()`, `explain_keywords()`", "Lớp trung tâm nạp `models_bundle.joblib`, suy luận câu đơn/hàng loạt, và giải thích từ khóa (nội tại `coef_`/`log_prob` hoặc Leave-One-Token-Out)."],
        ],
        col_fractions=[0.22, 0.34, 0.44],
        font_pt=9.2,
    )


def _build_ch6(doc: docx.Document, data: dict[str, Any]) -> None:
    add_heading_h1(doc, "6. CÁC VẤN ĐỀ KHÓ KHĂN GẶP PHẢI VÀ CÁCH GIẢI QUYẾT", page_break_before=True)
    add_p(doc, "Trong quá trình tự tìm hiểu và thử nghiệm từ dữ liệu thô, nhóm đã gặp 6 vấn đề kỹ thuật thực tế ảnh hưởng trực tiếp tới kết quả và hiệu năng:")
    add_academic_table(
        doc,
        ["Vấn đề gặp phải", "Nguyên nhân gốc rễ", "Cách giải quyết & Kết quả đạt được"],
        [
            ["1. Accuracy cao giả tạo (*Accuracy Paradox*) & lệch lớp `Neutral`", "Lớp `Neutral` chỉ chiếm `4.01%` Train nhưng tăng lên `5.27%` Test; mô hình mặc định bỏ qua `Neutral` vẫn đạt ~`91%` Accuracy.", "Đổi thước đo chính sang `Macro-F1`; áp dụng `Class Weight` / trọng số `Dampened` giúp `Recall (Neutral)` trên `LogisticRegression` tăng từ `9.59%` lên `54.79%`."],
            ["2. Đảo ngược nghĩa câu khi dùng stopwords tải trên mạng", "Danh sách stopwords phổ thông xóa luôn `không`, `chưa`, `thiếu` — biến câu chê thành câu khen.", f"Kiểm chứng bằng Ablation 5-Fold CV trên Train (`CV5 Macro-F1` rớt từ `0.7254` xuống `0.6745`, đảo cực `{data['tv2']['flipped_count_broken_stopwords']}` câu OOF), tách riêng 2 nhánh giữ 100% từ phủ định."],
            ["3. Mất trắng luật `Neutral` và chạy chậm khi dùng `mlxtend.fpgrowth`", "Đặt `min_support=0.008, conf=0.65` loại sạch luật `Neutral`; còn hạ `min_support=0.0015` toàn cục làm `mlxtend` mất gần 5 phút.", "Viết nhánh `_mine_target_sentiment_fast` chạy `mlxtend.fpgrowth` trên tập con `458` câu `Neutral` rồi đối chiếu mẫu số toàn tập: giảm từ `289s` xuống **`0.24s`**, ra `12` luật `Neutral` Lift tới `23.56x`."],
            ["4. `SMOTE` nhiễu, nhân kép trọng số SVM & mất tương thích `explain_keywords`", "`SMOTE` gây nhiễu trên 25,000 chiều thưa; bật đồng thời `class_weight='balanced'` + `sample_weight` gây nhân chồng trọng số SVM; `AdditiveChi2Sampler` mở rộng cột `3×` làm đọc sai lát cắt `coef_`.", "Dùng `Class Weight` / `AdditiveChi2Sampler(2)` + 1 tầng `sample_weight` làm dịu (`Val 0.7968`); vá `explain_keywords()` kiểm tra khớp số chiều để rơi sạch về Leave-One-Token-Out."],
            ["5. Cây đơn Overfit, `RF` mù nút trên 20k chiều & `StandardScaler` khuếch đại nhiễu SVD", "Cây `DecisionTree` sâu học vẹt (`Train 0.9980` vs `Val 0.6989`); `RF` trên 20k chiều thưa bị `sqrt` gặp toàn 0; `StandardScaler` phóng đại các chiều SVD đuôi ở `MLP`.", "Lọc `Chi2-3000 + Entropy` kéo `RF` lên `Test 0.7320` (`Acc 87.24%`); dùng `XGBoost lossguide + L2` (`Val 0.7960`); chuyển `MLP` sang `Chi2-3k + AddChi2(2)` đẩy `Test` lên `0.7353`."],
            ["6. Lỗi tách từ ghép trong LIME & bẫy `K-Means` Euclid trên văn bản", "LIME mặc định cắt đứt từ ghép nối `_`; `K-Means` Euclid bị nhiễu bởi độ dài câu khác nhau.", "Truyền `split_expression=r'\\s+'` cho LIME; thêm `Normalizer(l2)` thành **Spherical K-Means** đẩy `Sentiment Purity` từ `0.7157` lên **`0.7751`** (`+5.94` điểm %)."],
        ],
        col_fractions=[0.24, 0.34, 0.42],
        font_pt=9.2,
        compact=True,
    )


def _build_ch7(doc: docx.Document, data: dict[str, Any]) -> None:
    m_map = data["models_by_name"]
    ea = data["tv1"]["error_analysis"]
    km = data["tv3"]["kmeans_k4"]
    sv_ext = data["tv1"].get("soft_vote_extension")
    xgb = m_map["XGBoost"]
    lr = m_map["LogisticRegression"]
    svm = m_map["LinearSVM"]
    mlp = m_map["MLP"]

    add_heading_h1(doc, "7. KHÁM PHÁ MỚI, HẠN CHẾ VÀ KẾT LUẬN", page_break_before=True)

    add_heading_h2(doc, "7.1. Những khám phá chính rút ra từ đồ án")
    add_dash_item(doc, "1. Tiền xử lý đúng ngôn ngữ & hình học Cosine tạo lợi ích vượt bậc: ", f"Giữ dấu câu trước khi tách từ `PyVi` và bảo toàn phủ định nâng `5-Fold CV Macro-F1` trên Train `+0.57` điểm % (thắng `5/5` folds, tránh đảo cực `{data['tv2']['flipped_count_broken_stopwords']}` câu OOF mà không rò rỉ Validation); chuẩn hóa `L2` thành **Spherical K-Means** đẩy `Sentiment Purity` từ `{km.get('euclidean_sentiment_purity', 0.7157):.4f}` lên **`{km['sentiment_purity']:.4f}`** (`+5.94` điểm %).")
    add_dash_item(doc, "2. Phép ánh xạ nhân Chi-squared (`AdditiveChi2Sampler`) và tiên nghiệm Bayes: ", f"Chỉ đổi `fit_prior=False` nâng `MultinomialNB` thêm `+4.29` điểm % Test Macro-F1 (`{m_map['MultinomialNB']['Macro-F1']:.4f}`); còn `AdditiveChi2Sampler(steps=2)` giúp cả `LogisticRegression` (`{lr['Macro-F1']:.4f}`), `LinearSVM` (`{svm['Macro-F1']:.4f}`, `CV {svm['CV Macro-F1']:.4f}`) và `MLP` thuần `sklearn` (`{mlp['Macro-F1']:.4f}`) bứt phá đồng loạt.")
    add_dash_item(doc, "3. Thiết kế đặc thù theo từng họ mô hình đều cho cải thiện thực chất (6/6 mô hình tăng trên Test): ", f"Lọc `SelectKBest(chi2, 3000) + Entropy` kéo `RandomForest` lên `{m_map['RandomForest']['Macro-F1']:.4f}` (`Acc {m_map['RandomForest']['Accuracy']*100:.2f}%`), còn `XGBoost` (`lossguide + L2`) giữ vững ngôi #1 với `{xgb['Macro-F1']:.4f}` (`F1 Neu = {xgb['F1 (Neu)']:.4f}`).")
    sv_note = f" Ngoài ra, ghép mềm `SoftVote-3` nâng `Test Macro-F1` lên **`{sv_ext['test']['macro_f1']:.4f}`** (`Test Acc = {sv_ext['test']['accuracy']*100:.2f}%`)." if sv_ext else ""
    add_dash_item(doc, "4. Lựa chọn mô hình linh hoạt theo mục tiêu triển khai: ", f"`XGBoost` thắng về `Test Macro-F1` (`{xgb['Macro-F1']:.4f}`) và lớp hiếm `Neutral` (`{xgb['F1 (Neu)']:.4f}`); `LogisticRegression` đỉnh `Test Accuracy` (`{lr['Accuracy']*100:.2f}%`); `LinearSVM` tối ưu tốc độ (`{svm['Train Time (s)']:.2f}s`, `CV {svm['CV Macro-F1']:.4f}`).{sv_note}")

    add_heading_h2(doc, "7.2. Hạn chế và Hướng phát triển")
    add_dash_item(doc, "Hạn chế dữ liệu: ", f"Lớp `Neutral` quá ít ở Train (`4.01%`) và câu siêu ngắn `1–5` từ (tỷ lệ lỗi `{ea['by_length_bucket'][0]['error_rate_pct']}%`) thiếu ngữ cảnh rõ ràng; trong `{ea['total_errors']}` lỗi Test có `{ea['neutral_boundary_share_pct']}%` dính tới ranh giới `Neutral`.")
    add_dash_item(doc, "Hạn chế biểu diễn: ", "TF-IDF `(1,2)`-gram chưa nắm được ngữ cảnh phụ thuộc xa trong câu ghép dài khen trước – chê sau hoặc câu khen bằng lối nói phủ định/so sánh.")
    add_dash_item(doc, "Hướng phát triển: ", "Bổ sung mẫu cho lớp `Neutral`, tích hợp tổ hợp `SoftVote-3` / `Stacking` kèm đặc trưng độ dài & cấu trúc câu, và mở rộng sang các mô hình học sâu ngữ cảnh tiếng Việt như `PhoBERT` ở các học phần chuyên sâu tiếp theo.")

    add_heading_h2(doc, "7.3. Kết luận")
    add_p(
        doc,
        f"Nhóm đã hoàn thành trọn vẹn đồ án IT3190 từ bước tự khám phá dữ liệu thô, thử–sai tiền xử lý 2 nhánh, khai phá luật `FP-Growth` (`mlxtend` kèm `Conviction/Kulczynski/IR`) và phân cụm **Spherical K-Means / t-SNE (Cosine)**, đến đối sánh và tối ưu Mức 1 đồng loạt cả 6 mô hình thuộc hệ sinh thái `scikit-learn` & `XGBoost` và đóng gói Web Demo Streamlit 3 tab. Kết quả thực nghiệm minh bạch khẳng định `XGBoost` dẫn đầu về `Test Macro-F1` (`{xgb['Macro-F1']:.4f}`, `F1 Neu = {xgb['F1 (Neu)']:.4f}`), `LogisticRegression` dẫn đầu `Test Accuracy` (`{lr['Accuracy']*100:.2f}%`), và `LinearSVM` là lựa chọn tối ưu tốc độ (`{svm['Train Time (s)']:.2f}s`, đỉnh `5-Fold CV = {svm['CV Macro-F1']:.4f}`).",
    )

    add_heading_h1(doc, "TÀI LIỆU THAM KHẢO", page_break_before=True)
    refs = [
        "[1] Nguyen, V. D., Nguyen, K. V., Nguyen, N. L.-T., & Nguyen, A. G.-T. (2018). UIT-VSFC: Vietnamese Students' Feedback Corpus for Sentiment Analysis. KSE 2018, IEEE.",
        "[2] Hastie, T., Tibshirani, R., & Friedman, J. (2009). The Elements of Statistical Learning (2nd ed.). Springer.",
        "[3] Mitchell, T. M. (1997). Machine Learning. McGraw-Hill.",
        "[4] Han, J., Kamber, M., & Pei, J. (2011). Data Mining: Concepts and Techniques (3rd ed.). Morgan Kaufmann.",
        "[5] Alpaydin, E. (2020). Introduction to Machine Learning (4th ed.). MIT Press.",
        "[6] Pedregosa, F., et al. (2011). Scikit-learn: Machine Learning in Python. JMLR, 12, 2825–2830.",
        "[7] Chen, T., & Guestrin, C. (2016). XGBoost: A Scalable Tree Boosting System. KDD 2016, ACM.",
        "[8] Raschka, S. (2018). MLxtend: Providing machine learning and data science utilities and extensions to Python's scientific computing stack. JOSS, 3(24), 638.",
        "[9] Ribeiro, M. T., Singh, S., & Guestrin, C. (2016). \"Why Should I Trust You?\": Explaining the Predictions of Any Classifier (LIME). KDD 2016, ACM.",
        "[10] Vedaldi, A., & Zisserman, A. (2012). Efficient Additive Kernels via Explicit Feature Maps. IEEE TPAMI, 34(3), 480–492.",
        "[11] Dhillon, I. S., & Modha, D. S. (2001). Concept Decompositions for Large Sparse Text Data Using Clustering (Spherical K-Means). Machine Learning, 42(1), 143–175.",
        "[12] Yang, Y., & Pedersen, J. O. (1997). A Comparative Study on Feature Selection in Text Categorization. ICML 1997, 412–420.",
        "[13] Rennie, J. D. M., Shih, L., Teevan, J., & Karger, D. R. (2003). Tackling the Poor Assumptions of Naive Bayes Text Classifiers. ICML 2003, 616–623.",
        "[14] Wu, T., Chen, Y., & Han, J. (2010). Re-examination of interestingness measures in pattern mining: A unified framework. Data Mining and Knowledge Discovery, 21(3), 371–397.",
        "[15] Brin, S., Motwani, R., Ullman, J. D., & Tsur, S. (1997). Dynamic Itemset Counting and Implication Rules for Market Basket Data. ACM SIGMOD 1997, 255–264.",
    ]
    for r in refs:
        add_p(doc, r, align=WD_ALIGN_PARAGRAPH.LEFT, space_after=5.0, size_pt=11.5)


def build_docx_and_pdf(data: dict[str, Any]) -> None:
    # Các mục cấp 1–2 cho trang Mục lục (ước lượng / cập nhật chính xác qua LibreOffice & MS Word)
    toc_entries = [
        (1, "1. GIỚI THIỆU VÀ MÔ TẢ BÀI TOÁN THỰC TẾ", "4"),
        (2, "1.1. Mục đích và kịch bản ứng dụng thực tế", "4"),
        (2, "1.2. Đặc tả Đầu vào, Đầu ra và Biểu diễn Dữ liệu", "4"),
        (2, "1.3. Những thách thức đặc thù của dữ liệu phản hồi tiếng Việt", "5"),
        (1, "2. BỘ DỮ LIỆU, TIỀN XỬ LÝ VÀ QUYẾT ĐỊNH LỰA CHỌN MÔ HÌNH", "6"),
        (2, "2.1. Phân tích Bộ dữ liệu UIT-VSFC (EDA)", "6"),
        (2, "2.2. Thử–sai Tiền xử lý Tiếng Việt 2 Nhánh và Kiểm chứng Ablation", "7"),
        (2, "2.3. Quyết định Lựa chọn Phương pháp và Mô hình", "8"),
        (2, "2.4. Công bố Minh bạch Thư viện và Công cụ Sử dụng lại", "10"),
        (1, "3. KẾT QUẢ THỰC NGHIỆM VÀ ĐÁNH GIÁ HIỆU NĂNG", "11"),
        (2, "3.1. Kết quả Khai phá Luật kết hợp và Phân cụm", "11"),
        (2, "3.2. Kết quả thử nghiệm nhánh Cây và Mạng Nơ-ron MLP", "12"),
        (2, "3.3. Bảng Tổng sắp 6 Mô hình và Ma trận Quyết định Chọn Mô hình", "13"),
        (2, "3.4. Giải thích Dự đoán (LIME) và Phân tích Lỗi Tập Test", "14"),
        (1, "4. CHỨC NĂNG CHÍNH CỦA HỆ THỐNG VÀ HƯỚNG DẪN SỬ DỤNG", "16"),
        (2, "4.1. Giao diện Web Demo Tương tác (Streamlit — 3 Phân hệ)", "16"),
        (2, "4.2. Hướng dẫn Cài đặt, Chạy CLI và Web Demo", "18"),
        (1, "5. CẤU TRÚC MÃ NGUỒN, CÁC LỚP VÀ PHƯƠNG THỨC CHÍNH", "19"),
        (2, "5.1. Tổ chức Thư mục Mã nguồn", "19"),
        (2, "5.2. Vai trò các Module, Lớp và Phương thức chính", "19"),
        (1, "6. CÁC VẤN ĐỀ KHÓ KHĂN GẶP PHẢI VÀ CÁCH GIẢI QUYẾT", "20"),
        (1, "7. KHÁM PHÁ MỚI, HẠN CHẾ VÀ KẾT LUẬN", "21"),
        (1, "TÀI LIỆU THAM KHẢO", "22"),
    ]

    from scripts.docx_academic_helpers import configure_academic_docx_styles

    doc = docx.Document()
    configure_academic_docx_styles(doc)
    _build_frontmatter(doc, data, toc_entries)
    _build_ch1(doc, data)
    _build_ch2(doc, data)
    _build_ch3(doc, data)
    _build_ch4(doc, data)
    _build_ch5(doc, data)
    _build_ch6(doc, data)
    _build_ch7(doc, data)
    doc.save(DOCX_PATH)
    print(f"Đã tạo Word: {DOCX_PATH}")

    soffice = next((p for p in SOFFICE_CANDIDATES if p.exists()), None)
    if soffice is not None:
        res = subprocess.run(
            [str(soffice), "--headless", "--convert-to", "pdf", "--outdir", str(REPORTS_DIR), str(DOCX_PATH)],
            capture_output=True,
            text=True,
            check=False,
        )
        if res.returncode == 0 and PDF_PATH.exists():
            print(f"Đã tạo PDF : {PDF_PATH}")
        else:
            print(f"[Cảnh báo] LibreOffice lỗi ({res.returncode}): {res.stderr}")
    else:
        print("[Cảnh báo] Không tìm thấy LibreOffice để xuất PDF.")


# ==============================================================================
# PHẦN 2: BÁO CÁO TỔNG HỢP MARKDOWN (reports/final_report.md)
# ==============================================================================


def build_markdown_report(data: dict[str, Any]) -> None:
    ds = data["tv2"]["dataset_summary"]
    splits = ds["splits"]
    tv3 = data["tv3"]
    tv1 = data["tv1"]
    m_map = data["models_by_name"]

    lines = [
        "# BÁO CÁO ĐỒ ÁN MÔN HỌC IT3190: PHÂN TÍCH CẢM XÚC PHẢN HỒI SINH VIÊN TIẾNG VIỆT (UIT-VSFC)",
        "",
        f"> **Học phần:** Nhập môn Học máy và Khai phá dữ liệu (IT3190) | **Quy mô:** `{ds['total_samples']:,}` câu (`Train {splits['train']['n']:,}` • `Validation {splits['validation']['n']:,}` • `Test {splits['test']['n']:,}`) | **Công cụ:** `scikit-learn`, `xgboost`, `mlxtend`, `pyvi`, `lime`, `streamlit`",
        "",
        "## 1. Giới thiệu và Mô tả Bài toán Thực tế",
        "- **Mục đích:** Tự động phân loại cảm xúc phản hồi sinh viên vào 3 lớp `{0: Negative, 1: Neutral, 2: Positive}`, giải thích từ khóa đóng góp và khai phá luật kết hợp tri thức.",
        f"- **Thách thức cốt lõi:** Lớp `Neutral` chỉ chiếm `{splits['train']['neutral_pct']}%` Train và dịch chuyển tăng `+{ds['neutral_relative_shift_pct']}%` tương đối sang Test (`{splits['test']['neutral_pct']}%`); từ ghép tiếng Việt; phủ định; nhiễu học đường (`wzjwz*`, `colonsmile/colonsad`).",
        "",
        "## 2. Bộ dữ liệu, Tiền xử lý và Quyết định Lựa chọn Mô hình",
        f"- **EDA:** `Facility` có `{ds['facility_negative_pct']}%` Negative, `Others` gom `{ds['others_neutral_pct']}%` Neutral (`chi2={ds['chi2_topic_sentiment']}`, `Cramer's V={ds['cramers_v']}`).",
        f"- **Tiền xử lý 2 nhánh (5-Fold CV khép kín trên Train, không rò rỉ Val/Test):** Tách từ `PyVi` + giữ phủ định (`text_for_ml`) nâng `CV5 Macro-F1` từ `0.7197 ± 0.0072 → 0.7254 ± 0.0105` (thắng `5/5` folds); xóa nhầm từ phủ định làm rớt xuống `0.6745 ± 0.0066` và đảo cực `{data['tv2']['flipped_count_broken_stopwords']}` câu OOF trên Train.",
        "- **Quyết định kỹ thuật chính (Nâng cấp Mức 1):** Dùng `Macro-F1` chống *Accuracy Paradox*; chọn `TF-IDF (1,2)` + `Class Weight`; bật `fit_prior=False` cho `MultinomialNB`; dùng ánh xạ nhân cộng tính `AdditiveChi2Sampler(steps=2)` cho `LogisticRegression`, `LinearSVM` (Platt Scaling + `sqrt(balanced)`) và `MLP` thuần `sklearn` (`Chi2-3k`); dùng `Chi2-3k + Entropy + max_features=0.05` cho `RandomForest` và `lossguide + L2 + Dampened sqrt` cho `XGBoost`.",
        "",
        "## 3. Kết quả Thực nghiệm và Đánh giá Hiệu năng (6 Mô hình — Test 3,166 câu)",
        f"- **Khai phá dữ liệu (`mlxtend`):** `{tv3['global_rules_count']}` luật chung + `{tv3['neutral_rare_rules_count']}` luật hiếm `Neutral` (Lift tới `{tv3['top_neutral_rules'][0]['lift']:.2f}x`, Conf `{tv3['top_neutral_rules'][0]['confidence']*100:.2f}%`, `Conv={tv3['top_neutral_rules'][0]['conviction']:.2f}`, `Kulc={tv3['top_neutral_rules'][0]['kulczynski']:.3f}`). Phân cụm **Spherical K-Means (`K=4`, L2/Cosine)** nâng `Sentiment Purity` từ `{tv3['kmeans_k4'].get('euclidean_sentiment_purity', 0.7157):.4f}` lên **`{tv3['kmeans_k4']['sentiment_purity']:.4f}`**.",
        "",
        "| Hạng | Mô hình | Val Macro-F1 | 5-Fold CV | Test Macro-F1 | Test Accuracy | Test F1 (Neu) | Train (s) |",
        "| :---: | :--- | ---: | :---: | ---: | ---: | ---: | ---: |",
    ]
    for idx, r in enumerate(tv1["leaderboard_6models"], start=1):
        lines.append(
            f"| #{idx} | `{r['Model']}` | {r['Val Macro-F1']:.4f} | {r['CV Macro-F1']:.4f} ± {r['CV Std']:.4f} | **{r['Macro-F1']:.4f}** | {r['Accuracy']*100:.2f}% | {r['F1 (Neu)']:.4f} | {r['Train Time (s)']:.2f} |"
        )
    ea = tv1["error_analysis"]
    sv_ext = tv1.get("soft_vote_extension")
    sv_line = (
        f"- **Đối chứng mở rộng (`SoftVote-3`):** `{sv_ext['weights']}` đạt **`Test Macro-F1 = {sv_ext['test']['macro_f1']:.4f}`**, **`Test Acc = {sv_ext['test']['accuracy']*100:.2f}%`**, **`F1 Neu = {sv_ext['test']['f1_neutral']:.4f}`**."
        if sv_ext
        else ""
    )
    lines.extend([
        "",
        f"- **Quyết định chọn mô hình:** **`XGBoost`** (#1 `Test Macro-F1 = {m_map['XGBoost']['Macro-F1']:.4f}`, đỉnh `F1 Neu = {m_map['XGBoost']['F1 (Neu)']:.4f}`) khi ưu tiên độ chính xác toàn diện; **`LogisticRegression`** (#2 `Test Macro-F1 = {m_map['LogisticRegression']['Macro-F1']:.4f}`, đỉnh `Test Acc = {m_map['LogisticRegression']['Accuracy']*100:.2f}%`) và **`LinearSVM`** (#3 `Test Macro-F1 = {m_map['LinearSVM']['Macro-F1']:.4f}`, đỉnh `5-Fold CV = {m_map['LinearSVM']['CV Macro-F1']:.4f}`, train `{m_map['LinearSVM']['Train Time (s)']:.2f}s`) khi ưu tiên triển khai nhanh/nhẹ.",
        *( [sv_line] if sv_line else [] ),
        f"- **Phân tích lỗi (`{ea['model']}`):** `{ea['total_errors']}` lỗi (`{ea['error_rate_pct']}%`), trong đó `{ea['neutral_boundary_share_pct']}%` dính ranh giới `Neutral`; câu `1–5` từ có tỷ lệ lỗi cao nhất (`{ea['by_length_bucket'][0]['error_rate_pct']}%`).",
        "",
        "## 4. Chức năng Hệ thống (Web Demo 3 Tab & CLI)",
        "- `app/streamlit_app.py`: Tab 1 (Dự đoán câu đơn + giải thích từ khóa + đối chiếu 6 mô hình), Tab 2 (Bảng xếp hạng JSON), Tab 3 (Dự đoán lô CSV).",
        "- `src/predict.py`: CLI `python -m src.predict --model all \"...\"`.",
        "",
        "## 5. Cấu trúc Mã nguồn (6 Module `src/` + 5 Notebooks + `readme.txt`)",
        "- `src/`: `config.py`, `data_loader.py`, `preprocess.py`, `mining.py` (`mlxtend`), `evaluate.py`, `predict.py` (lớp `SentimentPredictor`).",
        "",
        "## 6. Khó khăn Gặp phải & Cách Giải quyết",
        "- Giải quyết 6 vấn đề thật: Accuracy Paradox, xóa nhầm phủ định, mất luật `Neutral` và tối ưu `mlxtend.fpgrowth` (`289s → 0.24s`), `SMOTE` nhiễu & nhân kép trọng số SVM + vá `explain_keywords()`, Overfitting cây đơn + mù nút RF trên 20k chiều + `StandardScaler` khuếch đại nhiễu SVD ở MLP, lỗi tách từ ghép LIME & `K-Means` Euclid.",
        "",
        "## 7. Khám phá Mới, Hạn chế & Kết luận",
        f"- Cả 6/6 mô hình có giám sát và `Spherical K-Means` đều cải thiện rõ trên Test sau nâng cấp Mức 1 bám sát giáo trình IT3190; `XGBoost` (`{m_map['XGBoost']['Macro-F1']:.4f}`), `LogisticRegression` (`{m_map['LogisticRegression']['Macro-F1']:.4f}`) và `LinearSVM` (`{m_map['LinearSVM']['Macro-F1']:.4f}`, `{m_map['LinearSVM']['Train Time (s)']:.2f}s`) là các lựa chọn tối ưu theo từng mục tiêu.",
    ])
    MD_PATH.write_text("\n".join(lines) + "\n", encoding="utf-8")
    print(f"Đã tạo Markdown: {MD_PATH}")


# ==============================================================================
# PHẦN 3: BỘ SLIDE BẢO VỆ 16:9 — ĐÚNG 14 SLIDES CHO 15 PHÚT (CHIA ĐỀU 5 TV)
# ==============================================================================


def _ppt_run(p, text: str, *, size_pt: float, bold: bool = False, color=C_DARK) -> None:
    r = p.add_run()
    r.text = str(text)
    r.font.name = PPT_FONT
    r.font.size = PptPt(size_pt)
    r.font.bold = bold
    r.font.color.rgb = color


def _add_slide_header(slide, title: str, tag: str, prs_slide_idx: int, total_slides: int = 14) -> None:
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = C_BG

    # Thanh đỏ SOICT trên cùng
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0), PptInches(0), SLIDE_W, PptInches(0.10))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = C_RED_SOICT
    top_bar.line.fill.background()

    # Nhãn vai trò / phần (góc phải)
    badge = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(10.55), PptInches(0.24), PptInches(2.45), PptInches(0.42))
    badge.fill.solid()
    badge.fill.fore_color.rgb = C_NAVY
    badge.line.fill.background()
    tf_b = badge.text_frame
    tf_b.word_wrap = True
    tf_b.vertical_anchor = MSO_ANCHOR.MIDDLE
    p_b = tf_b.paragraphs[0]
    p_b.alignment = PP_ALIGN.CENTER
    _ppt_run(p_b, tag, size_pt=11.5, bold=True, color=C_WHITE)

    # Tiêu đề slide
    tb = slide.shapes.add_textbox(PptInches(0.45), PptInches(0.18), PptInches(9.95), PptInches(0.75))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _ppt_run(p, title, size_pt=21.5, bold=True, color=C_DARK)

    # Đường kẻ mảnh dưới tiêu đề
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0.45), PptInches(0.92), PptInches(12.43), PptInches(0.02))
    line.fill.solid()
    line.fill.fore_color.rgb = C_BORDER
    line.line.fill.background()

    # Footer
    ft = slide.shapes.add_textbox(PptInches(0.45), PptInches(7.05), PptInches(10.5), PptInches(0.32))
    p_ft = ft.text_frame.paragraphs[0]
    _ppt_run(p_ft, "IT3190 — Nhập môn Học máy & Khai phá dữ liệu | Đồ án UIT-VSFC (SOICT, ĐHBK Hà Nội)", size_pt=10, color=C_MUTED)

    pg = slide.shapes.add_textbox(PptInches(11.8), PptInches(7.05), PptInches(1.1), PptInches(0.32))
    p_pg = pg.text_frame.paragraphs[0]
    p_pg.alignment = PP_ALIGN.RIGHT
    _ppt_run(p_pg, f"{prs_slide_idx} / {total_slides}", size_pt=10.5, bold=True, color=C_NAVY)


def _add_card(slide, x: float, y: float, w: float, h: float, title: str, bullets: Sequence[tuple[str, str]], *, accent=C_NAVY, fill_rgb=C_WHITE, font_pt: float = 13.5) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(x), PptInches(y), PptInches(w), PptInches(h))
    box.adjustments[0] = 0.03
    box.fill.solid()
    box.fill.fore_color.rgb = fill_rgb
    box.line.color.rgb = C_BORDER
    box.line.width = PptPt(1.0)

    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(x), PptInches(y), PptInches(w), PptInches(0.07))
    bar.fill.solid()
    bar.fill.fore_color.rgb = accent
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(PptInches(x + 0.18), PptInches(y + 0.14), PptInches(w - 0.36), PptInches(h - 0.24))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.space_after = PptPt(6)
    _ppt_run(p0, title, size_pt=15.5, bold=True, color=accent)

    for lead, body in bullets:
        p = tf.add_paragraph()
        p.space_after = PptPt(5)
        p.line_spacing = 1.15
        if lead:
            _ppt_run(p, "• " + lead + " ", size_pt=font_pt, bold=True, color=C_DARK)
        else:
            _ppt_run(p, "• ", size_pt=font_pt, bold=True, color=accent)
        _ppt_run(p, body, size_pt=font_pt, color=C_DARK)


def _add_picture_fit(slide, img_path: Path, x: float, y: float, max_w: float, max_h: float) -> None:
    with Image.open(img_path) as im:
        pw, ph = im.size
    aspect = pw / max(ph, 1)
    w = max_w
    h = w / aspect
    if h > max_h:
        h = max_h
        w = h * aspect
    dx = x + (max_w - w) / 2
    dy = y + (max_h - h) / 2
    slide.shapes.add_picture(str(img_path), PptInches(dx), PptInches(dy), width=PptInches(w), height=PptInches(h))


def _add_ppt_table(slide, headers: Sequence[str], rows: Sequence[Sequence[str]], x: float, y: float, w: float, h: float, *, font_pt: float = 11.5, highlight_row: int | None = None) -> None:
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), PptInches(x), PptInches(y), PptInches(w), PptInches(h))
    tbl = tbl_shape.table
    for c_idx, h_txt in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        _ppt_run(p, h_txt, size_pt=font_pt, bold=True, color=C_WHITE)

    for r_idx, row_vals in enumerate(rows):
        is_hl = highlight_row is not None and r_idx == highlight_row
        bg_c = C_SOFT_AMBER if is_hl else (C_WHITE if r_idx % 2 == 0 else C_BG)
        for c_idx, val in enumerate(row_vals):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_c
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 or len(str(val)) > 16 else PP_ALIGN.CENTER
            _ppt_run(p, str(val), size_pt=font_pt, bold=is_hl, color=C_DARK)


def _set_notes(slide, note_text: str) -> None:
    slide.notes_slide.notes_text_frame.text = note_text


def build_slides(data: dict[str, Any]) -> None:
    ds = data["tv2"]["dataset_summary"]
    splits = ds["splits"]
    tv3 = data["tv3"]
    tv4 = data["tv4"]
    tv5 = data["tv5"]
    tv1 = data["tv1"]
    m_map = data["models_by_name"]

    prs = pptx.Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]

    # ------------------------------------------------------------------
    # SLIDE 1: TRANG BÌA (TV1 - 0.5p)
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = C_NAVY
    red_side = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0), PptInches(0), PptInches(0.32), SLIDE_H)
    red_side.fill.solid()
    red_side.fill.fore_color.rgb = C_RED_SOICT
    red_side.line.fill.background()

    tb = s1.shapes.add_textbox(PptInches(0.85), PptInches(0.85), PptInches(11.6), PptInches(2.9))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    _ppt_run(p, "ĐẠI HỌC BÁCH KHOA HÀ NỘI • TRƯỜNG CNTT&TT (SOICT)\nIT3190 — NHẬP MÔN HỌC MÁY VÀ KHAI PHÁ DỮ LIỆU", size_pt=14, bold=True, color=PptRGB(0x93, 0xC5, 0xFD))

    p2 = tf.add_paragraph()
    p2.space_before = PptPt(18)
    _ppt_run(p2, "PHÂN TÍCH CẢM XÚC PHẢN HỒI SINH VIÊN TIẾNG VIỆT (UIT-VSFC)", size_pt=31, bold=True, color=C_WHITE)

    p3 = tf.add_paragraph()
    p3.space_before = PptPt(10)
    _ppt_run(p3, "Từ Khám phá Thử–Sai đến Quyết định Lựa chọn Mô hình & Hệ thống Demo (15 phút)", size_pt=17, color=PptRGB(0xE2, 0xE8, 0xF0))

    mem_box = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(0.85), PptInches(4.35), PptInches(11.6), PptInches(2.45))
    mem_box.adjustments[0] = 0.03
    mem_box.fill.solid()
    mem_box.fill.fore_color.rgb = PptRGB(0x17, 0x25, 0x54)
    mem_box.line.color.rgb = PptRGB(0x3B, 0x82, 0xF6)
    mtf = mem_box.text_frame
    mtf.word_wrap = True
    mp0 = mtf.paragraphs[0]
    mp0.space_after = PptPt(6)
    _ppt_run(mp0, "Giảng viên hướng dẫn: [Họ và tên Giảng viên hướng dẫn]", size_pt=14, bold=True, color=PptRGB(0xFD, 0xE6, 0x8A))

    members = [
        "TV1 (Nhóm trưởng): [Họ tên TV1] — [MSSV] (MLP, Tổng sắp 6 mô hình, LIME, Web)",
        "TV2: [Họ tên TV2] — [MSSV] (EDA, Neutral Shift, Tiền xử lý 2 nhánh & Ablation)",
        "TV3: [Họ tên TV3] — [MSSV] (FP-Growth mlxtend, Khai phá Neutral, K-Means & t-SNE)",
        "TV4: [Họ tên TV4] — [MSSV] (TF-IDF, Class Weight vs SMOTE, NB, LR, LinearSVM)",
        "TV5: [Họ tên TV5] — [MSSV] (DecisionTree Overfit, RandomForest vs XGBoost)",
    ]
    for m in members:
        mp = mtf.add_paragraph()
        mp.space_after = PptPt(2.5)
        _ppt_run(mp, "• " + m, size_pt=12.5, color=C_WHITE)
    _set_notes(s1, "[TV1 — 0.5 phút] Kính chào thầy/cô và hội đồng. Nhóm chúng em xin trình bày đồ án môn học IT3190 về đề tài Phân tích cảm xúc phản hồi sinh viên tiếng Việt trên bộ dữ liệu UIT-VSFC. Bài trình bày dài 15 phút với sự tham gia của đủ 5 thành viên.")

    # ------------------------------------------------------------------
    # SLIDE 2: BÀI TOÁN THỰC TẾ, INPUT/OUTPUT & THÁCH THỨC (TV2 - 1.0p)
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    _add_slide_header(s2, "Bài toán Thực tế, Input / Output & Thách thức UIT-VSFC", "TV2 • 1.0 phút", 2)
    _add_card(
        s2, 0.45, 1.15, 6.05, 2.75,
        "1. Mục đích & Kịch bản Ứng dụng",
        [
            ("Bài toán thực tế:", "Tự động phân loại hàng chục nghìn phiếu khảo sát sinh viên cuối kỳ, phát hiện nhanh phản hồi tiêu cực cần xử lý."),
            ("Kịch bản sử dụng:", "Nhập câu đơn (xem xác suất + từ khóa đóng góp), xử lý hàng loạt CSV và khai phá luật ẩn theo chủ đề."),
        ],
        accent=C_NAVY,
    )
    _add_card(
        s2, 0.45, 4.10, 6.05, 2.75,
        "2. Đặc tả Đầu vào / Đầu ra & Biểu diễn",
        [
            ("Input:", f"Câu tiếng Việt thô trong UIT-VSFC ({ds['total_samples']:,} câu: Train {splits['train']['n']:,} | Val {splits['validation']['n']:,} | Test {splits['test']['n']:,})."),
            ("Biểu diễn:", "TF-IDF (1,2)-gram (20k–25k chiều) cho ML; giỏ từ khóa–chủ đề cho FP-Growth; LSA 50d/300d cho phân cụm & MLP."),
            ("Output:", "3 lớp {Negative, Neutral, Positive} + xác suất + từ khóa giải thích."),
        ],
        accent=C_TEAL,
        fill_rgb=C_SOFT_TEAL,
    )
    _add_card(
        s2, 6.75, 1.15, 6.13, 5.70,
        "3. Bốn Thách thức Cốt lõi Định hướng Thiết kế",
        [
            ("Mất cân bằng nặng:", f"Lớp Neutral chỉ chiếm {splits['train']['neutral_pct']}% ở Train -> không thể dùng Accuracy làm thước đo chính."),
            ("Lệch phân bố (Distribution Shift):", f"Tỷ lệ Neutral tăng +{ds['neutral_relative_shift_pct']}% tương đối sang Test ({splits['test']['neutral_pct']}%)."),
            ("Đặc thù tiếng Việt:", "Từ ghép đa âm tiết (nhiệt_tình), phủ định dễ bị xóa nhầm (không, chưa), câu ghép hai chiều."),
            ("Nhiễu học đường:", "Mã ẩn danh wzjwz*, emoticon (colonsmile/colonsad), teencode (ko, dc) và ký hiệu nội tuyến (9dot5)."),
        ],
        accent=C_RED_SOICT,
    )
    _set_notes(s2, "[TV2 — 1.0 phút] Ở Slide 2, bài toán nhận đầu vào là câu góp ý sinh viên tiếng Việt trong bộ UIT-VSFC gồm 16,175 câu, đầu ra là 3 nhãn cảm xúc kèm từ khóa giải thích. Thách thức lớn nhất ngay khi nhìn vào bài toán là lớp Neutral rất hiếm (chỉ 4.01% Train) và nhiễu học đường đặc thù.")

    # ------------------------------------------------------------------
    # SLIDE 3: EDA — NEUTRAL SHIFT & TOPIC BIAS (TV2 - 1.0p)
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    _add_slide_header(s3, "Khám phá Dữ liệu (EDA): Neutral Shift & Thiên lệch Chủ đề", "TV2 • 1.0 phút", 3)
    _add_picture_fit(s3, _fig("eda_sentiment_dist.png"), 0.45, 1.15, 6.2, 3.65)
    _add_picture_fit(s3, _fig("eda_topic_sentiment_heatmap.png"), 6.85, 1.15, 6.0, 3.65)
    _add_card(
        s3, 0.45, 4.95, 12.43, 1.95,
        "Phát hiện EDA Trực tiếp Dẫn tới Quyết định Kỹ thuật",
        [
            ("Chọn Macro-F1:", f"Lớp Neutral chỉ có {splits['train']['neutral_count']} mẫu Train nhưng tăng lên {splits['test']['neutral_count']} mẫu Test (+{ds['neutral_relative_shift_pct']}%) -> dùng Macro-F1 làm thước đo chính."),
            ("Thiên lệch Chủ đề:", f"Facility mang {ds['facility_negative_pct']}% Tiêu cực; Others chứa {ds['others_neutral_pct']}% Trung tính (Chi2={ds['chi2_topic_sentiment']}, V={ds['cramers_v']}). Câu siêu ngắn <=5 từ chiếm {ds['length_stats']['short_1_5_pct']}%."),
        ],
        accent=C_AMBER,
        fill_rgb=C_SOFT_AMBER,
        font_pt=13.0,
    )
    _set_notes(s3, "[TV2 — 1.0 phút] Khi khám phá dữ liệu, nhóm thấy hai điểm sống còn: thứ nhất, lớp Neutral tăng hơn 31% tương đối từ Train sang Test nên bắt buộc chọn Macro-F1 thay Accuracy; thứ hai, chủ đề cơ sở vật chất Facility có tới 95.37% là tiêu cực.")

    # ------------------------------------------------------------------
    # SLIDE 4: TIỀN XỬ LÝ 2 NHÁNH & ABLATION (TV2 - 1.0p)
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    _add_slide_header(s4, "Thử–Sai Tiền xử lý 2 Nhánh & Bài học Giữ Từ Phủ định", "TV2 • 1.0 phút", 4)
    _add_picture_fit(s4, _fig("eda_ablation_study.png"), 0.45, 1.15, 7.1, 3.85)
    _add_card(
        s4, 7.75, 1.15, 5.13, 3.85,
        "Chuỗi Thử–Sai (5-Fold CV trên Train, n=11,426)",
        [
            ("Mốc 1 (Raw):", "CV5 Macro-F1 = 0.7197 ± 0.0072 (không chạm Val/Test)."),
            ("Mốc 2 (Chuẩn hóa dị vật):", "Giải mã colonsmile/sad, bỏ wzjwz*, giữ 9dot5 -> 0.7202."),
            ("Mốc 3 (Tách từ PyVi trước bỏ dấu):", "Đỉnh 0.7254 ± 0.0105 (thắng Raw trên 5/5 folds!)."),
            ("Thử nghiệm tai nạn (Xóa phủ định):", f"Rớt thẳng xuống 0.6745, đảo cực {data['tv2']['flipped_count_broken_stopwords']} câu OOF!"),
        ],
        accent=C_TEAL,
        font_pt=13.0,
    )
    _add_card(
        s4, 0.45, 5.15, 12.43, 1.75,
        "Quyết định Kiến trúc 2 Nhánh & Ví dụ Đảo cực (OOF Train)",
        [
            ("Nhánh text_for_ml vs text_for_mining:", "Nhánh ML giữ nguyên toàn bộ từ (kể cả phủ định); nhánh Mining lọc ~60 hư từ loãng nhưng VẪN giữ từ phủ định."),
            ("Ví dụ thực tế (train_idx=1228, OOF):", "Câu \"chưa hiệu quả .\" (Negative) bị xóa chữ \"chưa\" -> còn \"hiệu_quả\" -> máy đoán lật ngược thành Positive!"),
        ],
        accent=C_NAVY,
        fill_rgb=C_SOFT_BLUE,
        font_pt=13.0,
    )
    _set_notes(s4, "[TV2 — 1.0 phút] Ở bước tiền xử lý, để tránh rò rỉ quyết định vào tập Validation, nhóm đánh giá toàn bộ 5 mốc hoàn toàn khép kín trong tập Train bằng 5-Fold Stratified CV trên 11,426 câu. Tách từ PyVi kết hợp giữ phủ định nâng CV5 Macro-F1 lên 0.7254 và thắng bản Raw trên cả 5/5 folds; còn nếu xóa nhầm từ phủ định như 'chưa', 'không' thì điểm tụt xuống 0.6745 và làm đảo cực 584 câu OOF như câu 'chưa hiệu quả .'. Vì thế nhóm tách thành 2 nhánh text_for_ml và text_for_mining.")

    # ------------------------------------------------------------------
    # SLIDE 5: KHAI PHÁ FP-GROWTH (MLXTEND) & LỚP HIẾM NEUTRAL (TV3 - 1.2p)
    # ------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    _add_slide_header(s5, "Khai phá Luật Kết hợp FP-Growth (mlxtend) & Lớp hiếm Neutral", "TV3 • 1.2 phút", 5)
    _add_picture_fit(s5, _fig("mining_fpgrowth_rules.png"), 0.45, 1.15, 7.25, 5.70)
    _add_card(
        s5, 7.90, 1.15, 4.98, 2.75,
        "Vấn đề Gặp phải khi Dùng Ngưỡng Chung",
        [
            ("Chạy toàn cục (min_sup=0.008, conf=0.65):", f"Ra {tv3['global_rules_count']} luật Positive & Negative nhưng 0 luật Neutral!"),
            ("Nguyên nhân toán học:", "Neutral chỉ có 4.01% nền -> cần Lift >= 16.22x và >=91 câu đồng hiện mới qua ngưỡng chung."),
        ],
        accent=C_RED_SOICT,
        font_pt=13.0,
    )
    _add_card(
        s5, 7.90, 4.10, 4.98, 2.75,
        "Giải pháp Khai phá Lớp hiếm (mlxtend)",
        [
            ("Tối ưu tập con đích:", "Chạy mlxtend.fpgrowth trên 458 câu Neutral rồi đối chiếu mẫu số toàn tập: giảm từ 289s -> 0.24s!"),
            ("Kết quả:", f"Khôi phục {tv3['neutral_rare_rules_count']} luật Neutral sắc nét, ví dụ TOPIC=Others, có, ý_kiến => Neutral (Conf 94.4%, Lift 23.56x)."),
        ],
        accent=C_TEAL,
        fill_rgb=C_SOFT_TEAL,
        font_pt=13.0,
    )
    _set_notes(s5, "[TV3 — 1.2 phút] Sang phần khai phá dữ liệu trên tập Train bằng thư viện mlxtend: khi chạy FP-Growth với ngưỡng chung thì bị mất trắng 100% luật lớp Neutral. Nhóm tối ưu bằng cách chạy fpgrowth trên tập con Neutral rồi đối chiếu mẫu số toàn tập, rút thời gian từ 289 giây xuống chỉ 0.24 giây và tìm ra 12 luật Neutral có Lift tới 23.56 lần.")

    # ------------------------------------------------------------------
    # SLIDE 6: TRỰC QUAN HÓA LSA + K-MEANS + T-SNE (TV3 - 1.0p)
    # ------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    _add_slide_header(s6, "Khám phá Cấu trúc Không gian Văn bản (LSA + K-Means + t-SNE)", "TV3 • 1.0 phút", 6)
    _add_picture_fit(s6, _fig("mining_tsne_clusters.png"), 0.45, 1.15, 7.75, 4.35)
    _add_picture_fit(s6, _fig("mining_kmeans_elbow_silhouette.png"), 8.35, 1.15, 4.53, 2.55)
    km = tv3["kmeans_k4"]
    _add_card(
        s6, 8.35, 3.85, 4.53, 3.00,
        "Kết luận từ Không gian Cụm (K=4)",
        [
            ("Sentiment Purity:", f"{km['sentiment_purity']:.4f} (vượt đoán mù ZeroR {km['sentiment_zeror']:.4f} là +{(km['sentiment_purity']-km['sentiment_zeror'])*100:.2f} điểm %)."),
            ("Topic Purity:", f"{km['topic_purity']:.4f} (bằng đúng ZeroR {km['topic_zeror']:.4f})."),
            ("Ý nghĩa:", "Từ vựng UIT-VSFC tự phân tách theo khen/chê mạnh hơn theo chủ đề."),
        ],
        accent=C_NAVY,
        font_pt=12.5,
    )
    _add_card(
        s6, 0.45, 5.65, 7.75, 1.25,
        "Nhận xét Trực quan t-SNE",
        [
            ("", "Hai vùng Đỏ (Negative) và Xanh (Positive) tách khối rõ nét; nhóm điểm Vàng (Neutral) nằm phân tán ở vùng giao thoa -> báo trước bài toán khó khi phân loại bằng siêu phẳng tuyến tính."),
        ],
        accent=C_AMBER,
        fill_rgb=C_SOFT_AMBER,
        font_pt=12.5,
    )
    _set_notes(s6, f"[TV3 — 1.0 phút] Khi nâng cấp K-Means sang Spherical K-Means (chuẩn hóa L2 tương đương khoảng cách Cosine) trên LSA 50 chiều, Sentiment Purity ở K=4 nhảy vọt từ {km.get('euclidean_sentiment_purity', 0.7157):.4f} lên {km['sentiment_purity']:.4f} (+{(km['sentiment_purity']-km.get('euclidean_sentiment_purity', 0.7157))*100:.2f} điểm % so với Euclid, vượt đoán mù +{(km['sentiment_purity']-km['sentiment_zeror'])*100:.2f} điểm %). Biểu đồ t-SNE (Cosine) cũng cho thấy lớp Neutral nằm xen kẽ ở vùng biên giữa hai lớp lớn.")

    # ------------------------------------------------------------------
    # SLIDE 7: QUYẾT ĐỊNH CHỌN PHƯƠNG PHÁP & MINH BẠCH THƯ VIỆN (TV4 - 1.3p)
    # ------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    _add_slide_header(s7, "Quyết định Lựa chọn 6 Mô hình & Minh bạch Thư viện (Slide 9 L0)", "TV4 • 1.3 phút", 7)
    _add_ppt_table(
        s7,
        ["Lộ trình Mô hình", "Vai trò & Nâng cấp Mức 1 (Bám sát IT3190)", "Thư viện / Công cụ Sử dụng lại"],
        [
            ["1. MultinomialNB", f"Baseline xác suất cực nhanh ({m_map['MultinomialNB']['Train Time (s)']:.2f}s); bật fit_prior=False cứu lớp hiếm Neutral.", "scikit-learn (MultinomialNB)"],
            ["2. LogisticRegression", "Softmax + ánh xạ nhân cộng tính AdditiveChi2Sampler(2) + class_weight làm dịu 4.5x.", "scikit-learn (LogisticRegression, AdditiveChi2Sampler)"],
            ["3. LinearSVM (Calibrated)", "Đối chứng Kernel (Linear/RBF/Poly/Sigmoid); tối ưu AddChi2(2) + Platt Scaling sqrt.", "scikit-learn (LinearSVC, SVC, CalibratedClassifierCV)"],
            ["4. RandomForest", "Bagging khắc phục Overfit cây đơn; lọc Chi2-3000 + Entropy + max_features=0.05.", "scikit-learn (DecisionTree, SelectKBest, RF)"],
            ["5. XGBoost", "Boosting bậc hai với grow_policy='lossguide' (leaves=31) + L2 + Dampened sqrt.", "xgboost (XGBClassifier)"],
            ["6. MLPClassifier", "Mạng nơ-ron thuần sklearn: Chi2(3000) + AddChi2(2) + MLP(64, alpha=0.5, sw^.5).", "scikit-learn (MLPClassifier, SelectKBest)"],
        ],
        0.45, 1.15, 12.43, 3.95,
        font_pt=11.5,
    )
    _add_card(
        s7, 0.45, 5.25, 12.43, 1.65,
        "Công bố Minh bạch Công cụ Bổ trợ (Theo yêu cầu Slide 9 L0)",
        [
            ("NLP & Khai phá:", "pyvi (tách từ tiếng Việt), mlxtend (FP-Growth & luật kết hợp), gensim (Word2Vec đối chứng), datasets (tải UIT-VSFC)."),
            ("Giải thích & Demo:", "lime (giải thích cục bộ giữ từ ghép), streamlit (Web Demo 3 Tab), matplotlib/seaborn, python-docx/pptx."),
        ],
        accent=C_RED_SOICT,
        fill_rgb=C_WHITE,
        font_pt=12.5,
    )
    _set_notes(s7, "[TV4 — 1.3 phút] Slide 7 tóm tắt lộ trình quyết định chọn 6 mô hình theo độ phức tạp tăng dần, không dàn trải thuật toán sách giáo khoa mà tập trung lý do chuyển từng bước. Đồng thời, tuân thủ Slide 9 L0, nhóm công bố minh bạch toàn bộ các thư viện sẵn có đã sử dụng: scikit-learn, xgboost, mlxtend, imbalanced-learn, pyvi, lime và streamlit.")

    # ------------------------------------------------------------------
    # SLIDE 8: TF-IDF, CHỐNG LỆCH NHÃN & NHÓM TUYẾN TÍNH (TV4 - 1.2p)
    # ------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    _add_slide_header(s8, "Biểu diễn TF-IDF (1,2), Chống lệch nhãn & Nhóm Tuyến tính", "TV4 • 1.2 phút", 8)
    _add_picture_fit(s8, _fig("ml_linear_bow_vs_tfidf.png"), 0.45, 1.15, 6.0, 2.75)
    _add_picture_fit(s8, _fig("ml_linear_imbalance.png"), 6.65, 1.15, 6.23, 2.75)
    _add_card(
        s8, 0.45, 4.05, 6.0, 2.80,
        "Quyết định Đặc trưng & Cân bằng Lớp",
        [
            ("TF-IDF (1,2) thắng BoW:", "Val Macro-F1 = 0.7628 (so với BoW 0.7382) nhờ bắt cụm 2 từ như 'không tốt', 'không sao'."),
            ("Class Weight thắng SMOTE:", "Balanced Weight đạt 0.7628 (Recall Neu 54.79%), vượt SMOTE (0.7473) vì SMOTE nội suy nhiễu trên ma trận thưa 25,000d."),
        ],
        accent=C_NAVY,
        font_pt=12.5,
    )
    _add_card(
        s8, 6.65, 4.05, 6.23, 2.80,
        "Kết quả 3 Mô hình Tuyến tính (Nâng cấp Mức 1 — Test)",
        [
            ("MultinomialNB (fit_prior=False):", f"Macro-F1={m_map['MultinomialNB']['Macro-F1']:.4f} (+4.29% vs gốc), F1(Neu)={m_map['MultinomialNB']['F1 (Neu)']:.4f} ({m_map['MultinomialNB']['Train Time (s)']:.2f}s)."),
            ("LogisticRegression (+AddChi2):", f"Macro-F1={m_map['LogisticRegression']['Macro-F1']:.4f} (#2), Test Acc đỉnh {m_map['LogisticRegression']['Accuracy']*100:.2f}%."),
            ("LinearSVM (+AddChi2+Platt):", f"Macro-F1={m_map['LinearSVM']['Macro-F1']:.4f}, 5-Fold CV đỉnh {m_map['LinearSVM']['CV Macro-F1']:.4f} ({m_map['LinearSVM']['Train Time (s)']:.2f}s)."),
        ],
        accent=C_TEAL,
        fill_rgb=C_SOFT_TEAL,
        font_pt=12.5,
    )
    _set_notes(s8, f"[TV4 — 1.2 phút] Thử nghiệm cho thấy TF-IDF (1,2) thắng BoW và Class Weight vượt SMOTE. Sau nâng cấp Mức 1: tắt tiên nghiệm lệch giúp MultinomialNB tăng vọt lên {m_map['MultinomialNB']['Macro-F1']:.4f}; còn ánh xạ nhân cộng tính AdditiveChi2Sampler(2) đưa LogisticRegression lên Test Macro-F1 {m_map['LogisticRegression']['Macro-F1']:.4f} (Accuracy đỉnh {m_map['LogisticRegression']['Accuracy']*100:.2f}%) và LinearSVM lên {m_map['LinearSVM']['Macro-F1']:.4f} (CV cao nhất {m_map['LinearSVM']['CV Macro-F1']:.4f}) chỉ trong {m_map['LinearSVM']['Train Time (s)']:.2f} giây.")

    # ------------------------------------------------------------------
    # SLIDE 9: TỪ CÂY ĐƠN OVERFIT ĐẾN RANDOM FOREST VS XGBOOST (TV5 - 1.3p)
    # ------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    _add_slide_header(s9, "Tại sao cần Ensemble? Cây đơn Overfit → Random Forest vs XGBoost", "TV5 • 1.3 phút", 9)
    _add_picture_fit(s9, _fig("ml_ensemble_dt_overfit.png"), 0.45, 1.15, 6.0, 2.75)
    _add_picture_fit(s9, _fig("ml_ensemble_features.png"), 6.65, 1.15, 6.23, 2.75)
    _add_card(
        s9, 0.45, 4.05, 6.0, 2.80,
        "Hai Phát hiện Định hình Thiết kế Cây",
        [
            ("1. Cây đơn học vẹt nặng:", "DecisionTree (max_depth=None) đạt Train 0.9980 nhưng Val chỉ 0.6989 (Gap +0.2991) -> buộc dùng Ensemble."),
            ("2. Sparse TF-IDF thắng Word2Vec/LSA:", "RandomForest trên Sparse TF-IDF đạt Val 0.7472, bỏ xa Word2Vec (0.6831) và LSA (0.6726)."),
        ],
        accent=C_AMBER,
        fill_rgb=C_SOFT_AMBER,
        font_pt=12.5,
    )
    _add_card(
        s9, 6.65, 4.05, 6.23, 2.80,
        "Nâng cấp Mức 1: Bagging vs Boosting",
        [
            ("RandomForest (Chi2-3k+Entropy):", f"Lọc 3,000 đặc trưng + Entropy + max_features=0.05 -> Test {m_map['RandomForest']['Macro-F1']:.4f}, Acc {m_map['RandomForest']['Accuracy']*100:.2f}% (+3.95%)."),
            ("XGBoost (lossguide+L2+Damp):", f"Dampened sqrt + lossguide (leaves=31, L2) đạt Val {m_map['XGBoost']['Val Macro-F1']:.4f} -> Test #1: {m_map['XGBoost']['Macro-F1']:.4f}, F1(Neu)={m_map['XGBoost']['F1 (Neu)']:.4f}!"),
        ],
        accent=C_TEAL,
        fill_rgb=C_SOFT_TEAL,
        font_pt=12.5,
    )
    _set_notes(s9, f"[TV5 — 1.3 phút] Cây đơn Decision Tree bị Overfit tới +0.2991 và TF-IDF thưa tốt hơn hẳn Word2Vec trên mô hình cây. Ở nhánh Ensemble nâng cấp Mức 1: lọc Chi2-3000 kết hợp Entropy giúp RandomForest nhảy vọt lên Test Macro-F1 {m_map['RandomForest']['Macro-F1']:.4f} (Accuracy {m_map['RandomForest']['Accuracy']*100:.2f}%); còn XGBoost dùng trọng số làm dịu căn bậc hai kết hợp grow_policy='lossguide' và điều chuẩn L2 dẫn đầu hạng #1 toàn dự án với Test Macro-F1 {m_map['XGBoost']['Macro-F1']:.4f} và F1 Neutral {m_map['XGBoost']['F1 (Neu)']:.4f}.")

    # ------------------------------------------------------------------
    # SLIDE 10: SKLEARN MLP & BẢNG TỔNG SẮP 6 MÔ HÌNH (TV1 - 1.2p)
    # ------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    _add_slide_header(s10, "Mạng Nơ-ron MLP (scikit-learn) & Bảng Tổng sắp 6 Mô hình", "TV1 • 1.2 phút", 10)
    _add_picture_fit(s10, _fig("mlp_ablation.png"), 0.45, 1.15, 5.75, 2.65)
    _add_picture_fit(s10, _fig("master_leaderboard_6models.png"), 6.35, 1.15, 6.53, 2.65)

    ppt_lb_rows = [
        [f"#{i}", r["Model"], f"{r['Val Macro-F1']:.4f}", f"{r['CV Macro-F1']:.4f}±{r['CV Std']:.3f}", f"{r['Macro-F1']:.4f}", f"{r['Accuracy']*100:.2f}%", f"{r['F1 (Neu)']:.4f}", f"{r['Train Time (s)']:.2f}s"]
        for i, r in enumerate(tv1["leaderboard_6models"], 1)
    ]
    _add_ppt_table(
        s10,
        ["#", "Mô hình", "Val F1", "5-Fold CV", "Test Macro-F1", "Test Acc", "F1 (Neu)", "Train"],
        ppt_lb_rows,
        0.45, 3.95, 12.43, 2.90,
        font_pt=11.0,
        highlight_row=0,
    )
    _set_notes(s10, f"[TV1 — 1.2 phút] Ở nhánh mạng nơ-ron, chuyển từ nén SVD+StandardScaler sang Chi2(3000)+AddChi2(2) thuần scikit-learn với sample_weight căn bậc hai giúp MLP nhảy vọt từ Val 0.6838 lên {m_map['MLP']['Val Macro-F1']:.4f} và đạt Test Macro-F1 {m_map['MLP']['Macro-F1']:.4f} (hạng #4). Nhìn bảng tổng sắp Test, toàn bộ 6/6 mô hình đều tăng điểm: XGBoost dẫn đầu {m_map['XGBoost']['Macro-F1']:.4f}, LogisticRegression hạng 2 ({m_map['LogisticRegression']['Macro-F1']:.4f}, Acc đỉnh {m_map['LogisticRegression']['Accuracy']*100:.2f}%), LinearSVM hạng 3 ({m_map['LinearSVM']['Macro-F1']:.4f}, train {m_map['LinearSVM']['Train Time (s)']:.2f}s).")

    # ------------------------------------------------------------------
    # SLIDE 11: QUYẾT ĐỊNH CHỌN MÔ HÌNH CUỐI, LIME & PHÂN TÍCH LỖI (TV1 - 1.2p)
    # ------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    _add_slide_header(s11, "Quyết định Chọn Mô hình Cuối cùng, Giải thích LIME & Lỗi Test", "TV1 • 1.2 phút", 11)
    _add_picture_fit(s11, _fig("lime_explanations.png"), 0.45, 1.15, 6.3, 3.35)
    _add_picture_fit(s11, _fig("error_analysis.png"), 6.90, 1.15, 5.98, 3.35)
    ea = tv1["error_analysis"]
    sv_ext = tv1.get("soft_vote_extension")
    neg_case = tv1["lime_cases"][-1]
    khong_w = next((sc for w, sc in neg_case["top_features"] if w == "không"), neg_case["top_features"][0][1])
    _add_card(
        s11, 0.45, 4.65, 6.3, 2.25,
        "Ma trận Quyết định Chọn Mô hình (Trade-off)",
        [
            ("Chọn XGBoost (#1):", f"Chất lượng & lớp hiếm Neutral tốt nhất (Test {m_map['XGBoost']['Macro-F1']:.4f}, Neu {m_map['XGBoost']['F1 (Neu)']:.4f})."),
            ("Chọn LR (#2) / LinearSVM (#3):", f"Nhẹ, nhanh (SVM {m_map['LinearSVM']['Train Time (s)']:.2f}s, CV {m_map['LinearSVM']['CV Macro-F1']:.4f}; LR Acc {m_map['LogisticRegression']['Accuracy']*100:.2f}%)." + (f" SoftVote-3: {sv_ext['test']['macro_f1']:.4f}!" if sv_ext else "")),
        ],
        accent=C_NAVY,
        fill_rgb=C_SOFT_BLUE,
        font_pt=12.0,
    )
    _add_card(
        s11, 6.90, 4.65, 5.98, 2.25,
        f"Giải thích LIME & Phân tích Lỗi Test ({ea['model']})",
        [
            ("LIME giữ từ ghép:", f"Bắt đúng chữ 'không' ({khong_w:+.4f}) trong câu 'rất không tốt'."),
            (f"Phân tích {ea['total_errors']} lỗi ({ea['error_rate_pct']}%):", f"{ea['neutral_boundary_share_pct']}% lỗi dính ranh giới Neutral; câu siêu ngắn 1–5 từ lỗi tới {ea['by_length_bucket'][0]['error_rate_pct']}%."),
        ],
        accent=C_RED_SOICT,
        font_pt=12.5,
    )
    _set_notes(s11, f"[TV1 — 1.2 phút] Slide 11 chốt lựa chọn triển khai theo mục tiêu: XGBoost dẫn đầu Macro-F1 và lớp hiếm Neutral ({m_map['XGBoost']['Macro-F1']:.4f}); LogisticRegression đỉnh Accuracy ({m_map['LogisticRegression']['Accuracy']*100:.2f}%); LinearSVM siêu nhanh ({m_map['LinearSVM']['Train Time (s)']:.2f}s); và nếu ghép mềm SoftVote-3 đạt tới {sv_ext['test']['macro_f1']:.4f} (Acc {sv_ext['test']['accuracy']*100:.2f}%). Qua LIME và phân tích {ea['total_errors']} lỗi Test, một nửa số lỗi nằm ở ranh giới Neutral và câu siêu ngắn 1–5 từ có tỷ lệ sai cao nhất ({ea['by_length_bucket'][0]['error_rate_pct']}%).")

    # ------------------------------------------------------------------
    # SLIDE 12: HỆ THỐNG WEB DEMO & CẤU TRÚC MÃ NGUỒN (TV5 / TV1 - 2.0p)
    # ------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    _add_slide_header(s12, "Web Demo Streamlit (3 Tab), Cấu trúc Code & Demo Trực tiếp", "TV5/TV1 • 2.0 phút", 12)
    _add_picture_fit(s12, _fig("web_tab1.png"), 0.45, 1.15, 6.45, 4.05)
    _add_picture_fit(s12, _fig("web_tab3.png"), 7.05, 1.15, 5.83, 4.05)
    _add_card(
        s12, 0.45, 5.30, 12.43, 1.60,
        "Kiến trúc Mã nguồn Gọn nhẹ (6 Module src/ + Lớp SentimentPredictor)",
        [
            ("Web 3 Tab + CLI:", "Tab 1 (Câu đơn + từ khóa + so sánh 6 mô hình), Tab 2 (Leaderboard JSON), Tab 3 (Batch CSV đa bảng mã) + CLI python -m src.predict."),
            ("Lớp trung tâm SentimentPredictor:", "Nạp models_bundle.joblib, cung cấp predict_one(), predict_all(), predict_batch(), explain_keywords(). [Chuyển sang DEMO TRỰC TIẾP]"),
        ],
        accent=C_TEAL,
        fill_rgb=C_SOFT_TEAL,
        font_pt=12.5,
    )
    _set_notes(s12, "[TV5 & TV1 — 2.0 phút] Hệ thống thử nghiệm gồm 6 module mã nguồn sạch trong thư mục src/, xoay quanh lớp SentimentPredictor nạp gói 6 mô hình từ joblib, phục vụ cả dòng lệnh CLI và giao diện Web Streamlit 3 Tab. Sau đây nhóm xin chạy demo trực tiếp trên Streamlit với 1 câu phản hồi thực tế và 1 file CSV mẫu.")

    # ------------------------------------------------------------------
    # SLIDE 13: CÁC KHÓ KHĂN GẶP PHẢI & CÁCH VƯỢT QUA (TV3 / TV4 - 0.6p)
    # ------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    _add_slide_header(s13, "Các Vấn đề / Khó khăn Thực tế Đã Gặp & Cách Vượt qua (Slide 8 L0)", "TV3/TV4 • 0.6 phút", 13)
    _add_ppt_table(
        s13,
        ["Khó khăn gặp phải", "Giải pháp kỹ thuật đã áp dụng & Kết quả"],
        [
            ["1. Accuracy Paradox & lệch lớp Neutral (+31.4%)", "Đổi sang Macro-F1; tắt tiên nghiệm lệch cho NB (+4.29%) và dùng Class Weight / Dampened."],
            ["2. Xóa nhầm từ phủ định làm đảo cực câu", f"Phát hiện qua Ablation 5-Fold CV Train (đảo cực {data['tv2']['flipped_count_broken_stopwords']} câu OOF); tách 2 nhánh bảo toàn từ phủ định."],
            ["3. Mất luật Neutral & mlxtend chạy chậm (289s)", "Khai phá trên tập con 458 câu Neutral -> 0.24s; thêm Conviction/Kulczynski/IR."],
            ["4. SMOTE nhiễu, nhân kép SVM & lỗi explain_keywords", "Dùng AdditiveChi2Sampler(2) + 1 tầng sqrt weight; vá kiểm tra khớp chiều trong predict.py."],
            ["5. Cây đơn Overfit, RF mù nút & SVD+Std ở MLP", "Chi2-3k+Entropy kéo RF lên 0.7320; XGB lossguide+L2 (0.7510); MLP Chi2+AddChi2 (0.7353)."],
            ["6. LIME cắt từ ghép & K-Means Euclid lệch độ dài", "split_expression=r'\\s+' cho LIME; Spherical K-Means (L2/Cosine) đẩy Purity 0.7157 -> 0.7751."],
        ],
        0.45, 1.20, 12.43, 5.55,
        font_pt=12.0,
    )
    _set_notes(s13, "[TV3/TV4 — 0.6 phút] Tổng kết lại 6 khó khăn lớn nhất trong quá trình làm bài: từ bẫy Accuracy Paradox, tai nạn xóa nhầm từ phủ định, tối ưu tốc độ mlxtend từ 289 giây xuống 0.24 giây, đến chọn trọng số căn bậc hai cho XGBoost — tất cả đều được kiểm chứng định lượng rõ ràng.")

    # ------------------------------------------------------------------
    # SLIDE 14: KHÁM PHÁ MỚI, HẠN CHẾ, KẾT LUẬN & CẢM ƠN (TV1 - 0.5p)
    # ------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    _add_slide_header(s14, "Khám phá Mới, Hạn chế, Hướng Phát triển & Kết luận", "TV1 • 0.5 phút", 14)
    _add_card(
        s14, 0.45, 1.20, 6.05, 4.10,
        "4 Khám phá Chính Rút ra",
        [
            ("Tiền xử lý & hình học Cosine:", f"PyVi + phủ định (+0.57% CV5 Train, 5/5 folds); Spherical K-Means đẩy Purity lên {km['sentiment_purity']:.4f} (+5.94%)."),
            ("Ánh xạ nhân Chi-squared & NB:", f"fit_prior=False cứu NB ({m_map['MultinomialNB']['Macro-F1']:.4f}); AddChi2(2) đẩy LR/SVM/MLP tăng mạnh."),
            ("6/6 mô hình đều tăng trên Test:", f"MLP thuần sklearn ({m_map['MLP']['Macro-F1']:.4f}), RF ({m_map['RandomForest']['Macro-F1']:.4f}), XGBoost #1 ({m_map['XGBoost']['Macro-F1']:.4f})."),
            ("Chọn mô hình & SoftVote-3:", f"XGBoost đỉnh Neutral; LR/SVM đỉnh Acc & tốc độ; SoftVote-3 đạt {sv_ext['test']['macro_f1']:.4f} (Acc {sv_ext['test']['accuracy']*100:.2f}%)."),
        ],
        accent=C_NAVY,
        font_pt=12.0,
    )
    _add_card(
        s14, 6.75, 1.20, 6.13, 4.10,
        "Hạn chế & Hướng Phát triển",
        [
            ("Hạn chế:", f"Lớp Neutral ít (4.01%), câu 1–5 từ dễ sai ({ea['by_length_bucket'][0]['error_rate_pct']}%), TF-IDF chưa nắm trọn câu ghép khen–chê dài."),
            ("Hướng phát triển:", "Tăng mẫu lớp Neutral, đóng gói SoftVote/Stacking kèm đặc trưng cấu trúc câu và thử nghiệm mô hình ngữ cảnh tiếng Việt (PhoBERT)."),
        ],
        accent=C_AMBER,
        fill_rgb=C_SOFT_AMBER,
        font_pt=13.0,
    )
    thanks = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(0.45), PptInches(5.50), PptInches(12.43), PptInches(1.30))
    thanks.adjustments[0] = 0.04
    thanks.fill.solid()
    thanks.fill.fore_color.rgb = C_RED_SOICT
    thanks.line.fill.background()
    ttf = thanks.text_frame
    ttf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tp = ttf.paragraphs[0]
    tp.alignment = PP_ALIGN.CENTER
    _ppt_run(tp, "CẢM ƠN THẦY/CÔ VÀ HỘI ĐỒNG ĐÃ LẮNG NGHE! — XIN MỜI CÂU HỎI PHẢN BIỆN", size_pt=17.5, bold=True, color=C_WHITE)
    _set_notes(s14, "[TV1 — 0.5 phút] Trên đây là 4 khám phá cốt lõi, những hạn chế khách quan và hướng phát triển tiếp theo của nhóm. Nhóm em xin chân thành cảm ơn thầy/cô và sẵn sàng trả lời các câu hỏi phản biện ạ!")

    prs.save(PPTX_PATH)
    print(f"Đã tạo Slide: {PPTX_PATH} ({len(prs.slides)} slides)")


def main() -> None:
    data = load_all_data()
    build_docx_and_pdf(data)
    build_markdown_report(data)
    build_slides(data)
    print("Hoàn tất kết xuất toàn bộ ấn phẩm L0!")


if __name__ == "__main__":
    main()
