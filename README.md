# 🎓 Phân tích Cảm xúc Phản hồi Sinh viên Tiếng Việt (UIT-VSFC)
**Đồ án môn học IT3190 — Nhập môn Học máy và Khai phá dữ liệu (SOICT, ĐHBK Hà Nội)**

Dự án giải quyết bài toán phân loại cảm xúc phản hồi sinh viên tiếng Việt vào 3 lớp `{0: Negative, 1: Neutral, 2: Positive}` trên bộ dữ liệu chuẩn **UIT-VSFC** (`16,175` câu: `Train 11,426` | `Validation 1,583` | `Test 3,166`), kết hợp **Khai phá Luật kết hợp `FP-Growth` (`mlxtend`)**, **Trực quan hóa cụm `LSA + K-Means + t-SNE`**, và đối sánh quyết định lựa chọn trên **6 mô hình tiêu biểu** thuộc hệ sinh thái **Scikit-learn & XGBoost**: `MultinomialNB`, `LogisticRegression`, `LinearSVM`, `RandomForest`, `XGBoost`, và `MLPClassifier`.

---

## 🏆 Bảng Tổng sắp Thực nghiệm Chính thức (6 Mô hình — Nâng cấp Mức 1, Tập Test 3,166 câu)

| Hạng | Mô hình | Nhóm phương pháp (Nâng cấp Mức 1) | TV | Val Macro-F1 | 5-Fold CV (Train) | Test Macro-F1 | Test Accuracy | Test F1 (Neutral) | Train (s) |
| :---: | :--- | :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **#1** | **`XGBoost`** | Boosting (`lossguide` + L2 + `Dampened`) | **TV5** | 0.7960 | 0.7514 ± 0.0123 | **0.7510** | 87.65% | **0.4494** | 30.57 |
| **#2** | **`LogisticRegression`** | Tuyến tính Softmax + `AddChi2(2)` | **TV4** | 0.7833 | 0.7556 ± 0.0210 | **0.7462** | **89.39%** | 0.4027 | 4.04 |
| **#3** | **`LinearSVM`** | Tối đa hóa lề + `AddChi2(2)` + Platt | **TV4** | **0.7968** | **0.7592 ± 0.0189** | **0.7443** | 89.17% | 0.3987 | 1.36 |
| **#4** | `MLP` | Mạng Nơ-ron thuần `sklearn` (`Chi2-3k + AddChi2(2)`) | **TV1** | 0.7808 | 0.7369 ± 0.0138 | **0.7353** | 88.44% | 0.3818 | 30.86 |
| **#5** | `RandomForest` | Bagging (`Chi2-3k` + `Entropy` + `max_f=0.05`) | **TV5** | 0.7669 | 0.7349 ± 0.0223 | **0.7320** | 87.24% | 0.4039 | 1.78 |
| **#6** | `MultinomialNB` | Xác suất sinh (`fit_prior=False`) | **TV4** | 0.7707 | 0.7103 ± 0.0206 | **0.6894** | 86.83% | 0.2766 | **0.51** |

> **Đối chứng mở rộng (`SoftVote-3` = `0.45·LinearSVM + 0.25·LR + 0.30·XGBoost`):** đạt **`Test Macro-F1 = 0.7641`**, **`Test Accuracy = 89.58%`**, **`Test F1 (Neutral) = 0.4543`**. Phân cụm **Spherical K-Means (`K=4`, L2/Cosine)** đạt **`Sentiment Purity = 0.7751`** (`+5.94` điểm % so với `K-Means` Euclid `0.7157`).

---

## 📦 Ấn phẩm Bàn giao Cuối kỳ (Chuẩn Slide L0 — IT3190)

- 📄 **Báo cáo Đồ án Word & PDF (7 Chương theo Slide 8–9 L0, trọng tâm Quyết định Chọn Mô hình):**
  - [`reports/Bao_Cao_BTL_UIT_VSFC.docx`](reports/Bao_Cao_BTL_UIT_VSFC.docx)
  - [`reports/Bao_Cao_BTL_UIT_VSFC.pdf`](reports/Bao_Cao_BTL_UIT_VSFC.pdf)
- 📝 **Bản Tổng hợp Markdown:** [`reports/final_report.md`](reports/final_report.md)
- 🖥️ **Bộ Slide Bảo vệ 16:9 (14 slides ~ 15 phút + Speaker Notes):** [`reports/Slide_Bao_Ve_BTL_UIT_VSFC.pptx`](reports/Slide_Bao_Ve_BTL_UIT_VSFC.pptx)
- 📋 **Hướng dẫn Cài đặt & Chạy chi tiết (theo Slide 8 L0):** [`readme.txt`](readme.txt)

---

## 🚀 Hướng dẫn Cài đặt & Sử dụng Nhanh

### Bước 1: Tạo môi trường & cài thư viện
```powershell
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
```

### Bước 2: Tải & Tiền xử lý 2 nhánh UIT-VSFC
```powershell
python -m src.data_loader
```

### Bước 3: Danh mục 5 Notebooks Thực nghiệm (`notebooks/`)
| File Notebook | Phụ trách | Nội dung thử–sai chính |
| :--- | :---: | :--- |
| `01_eda_va_tien_xu_ly_tv2.ipynb` | **TV2** | Khám phá phân bố lệch `Neutral`, `Topic × Sentiment`, ngoại lai IQR & Thử–sai tiền xử lý 5 cấp độ |
| `02_khai_pha_du_lieu_tv3.ipynb` | **TV3** | Luật kết hợp `FP-Growth` (`mlxtend`) + Khai phá lớp hiếm `Neutral` & Cụm `LSA + K-Means + t-SNE` |
| `03_mo_hinh_xac_suat_tuyen_tinh_tv4.ipynb` | **TV4** | So sánh `BoW/TF-IDF`, `SMOTE` vs `Class Weight`, `MultinomialNB`, `LogisticRegression`, `LinearSVM` |
| `04_mo_hinh_cay_va_ensemble_tv5.ipynb` | **TV5** | Chẩn đoán Overfitting cây đơn, `TF-IDF` vs `Word2Vec/LSA`, `RandomForest` vs `XGBoost` |
| `05_mang_noron_mlp_va_tong_hop_tv1.ipynb` | **TV1** | `sklearn MLPClassifier`, Bảng tổng sắp 6 mô hình, Ma trận quyết định, `LIME` & Phân tích lỗi |

### Bước 4: Dự đoán CLI, Web Demo, Kiểm tra & Xuất Báo cáo
```powershell
# 1. Dự đoán trực tiếp 1 câu bằng cả 6 mô hình:
python -m src.predict --model all "Thầy giảng rất nhiệt tình dễ hiểu nhưng phòng máy hơi nóng colonsad"

# 2. Chạy Web Demo Streamlit 3 Tab:
streamlit run app/streamlit_app.py

# 3. Kiểm tra nhanh toàn dự án:
pytest tests/test_smoke.py -v

# 4. Kết xuất lại Báo cáo (.docx, .pdf, .md) & Slide (.pptx):
python scripts/build_deliverables_l0.py
```
