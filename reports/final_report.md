# BÁO CÁO ĐỒ ÁN MÔN HỌC IT3190: PHÂN TÍCH CẢM XÚC PHẢN HỒI SINH VIÊN TIẾNG VIỆT (UIT-VSFC)

> **Học phần:** Nhập môn Học máy và Khai phá dữ liệu (IT3190) | **Quy mô:** `16,175` câu (`Train 11,426` • `Validation 1,583` • `Test 3,166`) | **Công cụ:** `scikit-learn`, `xgboost`, `mlxtend`, `pyvi`, `lime`, `streamlit`

## 1. Giới thiệu và Mô tả Bài toán Thực tế
- **Mục đích:** Tự động phân loại cảm xúc phản hồi sinh viên vào 3 lớp `{0: Negative, 1: Neutral, 2: Positive}`, giải thích từ khóa đóng góp và khai phá luật kết hợp tri thức.
- **Thách thức cốt lõi:** Lớp `Neutral` chỉ chiếm `4.01%` Train và dịch chuyển tăng `+31.42%` tương đối sang Test (`5.27%`); từ ghép tiếng Việt; phủ định; nhiễu học đường (`wzjwz*`, `colonsmile/colonsad`).

## 2. Bộ dữ liệu, Tiền xử lý và Quyết định Lựa chọn Mô hình
- **EDA:** `Facility` có `95.37%` Negative, `Others` gom `28.65%` Neutral (`chi2=2833.17`, `Cramer's V=0.3521`).
- **Tiền xử lý 2 nhánh (5-Fold CV khép kín trên Train, không rò rỉ Val/Test):** Tách từ `PyVi` + giữ phủ định (`text_for_ml`) nâng `CV5 Macro-F1` từ `0.7197 ± 0.0072 → 0.7254 ± 0.0105` (thắng `5/5` folds); xóa nhầm từ phủ định làm rớt xuống `0.6745 ± 0.0066` và đảo cực `584` câu OOF trên Train.
- **Quyết định kỹ thuật chính (Nâng cấp Mức 1):** Dùng `Macro-F1` chống *Accuracy Paradox*; chọn `TF-IDF (1,2)` + `Class Weight`; bật `fit_prior=False` cho `MultinomialNB`; dùng ánh xạ nhân cộng tính `AdditiveChi2Sampler(steps=2)` cho `LogisticRegression`, `LinearSVM` (Platt Scaling + `sqrt(balanced)`) và `MLP` thuần `sklearn` (`Chi2-3k`); dùng `Chi2-3k + Entropy + max_features=0.05` cho `RandomForest` và `lossguide + L2 + Dampened sqrt` cho `XGBoost`.

## 3. Kết quả Thực nghiệm và Đánh giá Hiệu năng (6 Mô hình — Test 3,166 câu)
- **Khai phá dữ liệu (`mlxtend`):** `391` luật chung + `12` luật hiếm `Neutral` (Lift tới `23.56x`, Conf `94.44%`, `Conv=17.28`, `Kulc=0.491`). Phân cụm **Spherical K-Means (`K=4`, L2/Cosine)** nâng `Sentiment Purity` từ `0.7157` lên **`0.7751`**.

| Hạng | Mô hình | Val Macro-F1 | 5-Fold CV | Test Macro-F1 | Test Accuracy | Test F1 (Neu) | Train (s) |
| :---: | :--- | ---: | :---: | ---: | ---: | ---: | ---: |
| #1 | `XGBoost` | 0.7960 | 0.7514 ± 0.0123 | **0.7510** | 87.65% | 0.4494 | 30.57 |
| #2 | `LogisticRegression` | 0.7833 | 0.7556 ± 0.0210 | **0.7462** | 89.39% | 0.4027 | 4.04 |
| #3 | `LinearSVM` | 0.7968 | 0.7592 ± 0.0189 | **0.7443** | 89.17% | 0.3987 | 1.36 |
| #4 | `MLP` | 0.7808 | 0.7369 ± 0.0138 | **0.7353** | 88.44% | 0.3818 | 30.86 |
| #5 | `RandomForest` | 0.7669 | 0.7349 ± 0.0223 | **0.7320** | 87.24% | 0.4039 | 1.78 |
| #6 | `MultinomialNB` | 0.7707 | 0.7103 ± 0.0206 | **0.6894** | 86.83% | 0.2766 | 0.51 |

- **Quyết định chọn mô hình:** **`XGBoost`** (#1 `Test Macro-F1 = 0.7510`, đỉnh `F1 Neu = 0.4494`) khi ưu tiên độ chính xác toàn diện; **`LogisticRegression`** (#2 `Test Macro-F1 = 0.7462`, đỉnh `Test Acc = 89.39%`) và **`LinearSVM`** (#3 `Test Macro-F1 = 0.7443`, đỉnh `5-Fold CV = 0.7592`, train `1.36s`) khi ưu tiên triển khai nhanh/nhẹ.
- **Đối chứng mở rộng (`SoftVote-3`):** `0.45*LinearSVM + 0.25*LR + 0.30*XGBoost` đạt **`Test Macro-F1 = 0.7641`**, **`Test Acc = 89.58%`**, **`F1 Neu = 0.4543`**.
- **Phân tích lỗi (`XGBoost`):** `391` lỗi (`12.35%`), trong đó `50.13%` dính ranh giới `Neutral`; câu `1–5` từ có tỷ lệ lỗi cao nhất (`20.65%`).

## 4. Chức năng Hệ thống (Web Demo 3 Tab & CLI)
- `app/streamlit_app.py`: Tab 1 (Dự đoán câu đơn + giải thích từ khóa + đối chiếu 6 mô hình), Tab 2 (Bảng xếp hạng JSON), Tab 3 (Dự đoán lô CSV).
- `src/predict.py`: CLI `python -m src.predict --model all "..."`.

## 5. Cấu trúc Mã nguồn (6 Module `src/` + 5 Notebooks + `readme.txt`)
- `src/`: `config.py`, `data_loader.py`, `preprocess.py`, `mining.py` (`mlxtend`), `evaluate.py`, `predict.py` (lớp `SentimentPredictor`).

## 6. Khó khăn Gặp phải & Cách Giải quyết
- Giải quyết 6 vấn đề thật: Accuracy Paradox, xóa nhầm phủ định, mất luật `Neutral` và tối ưu `mlxtend.fpgrowth` (`289s → 0.24s`), `SMOTE` nhiễu & nhân kép trọng số SVM + vá `explain_keywords()`, Overfitting cây đơn + mù nút RF trên 20k chiều + `StandardScaler` khuếch đại nhiễu SVD ở MLP, lỗi tách từ ghép LIME & `K-Means` Euclid.

## 7. Khám phá Mới, Hạn chế & Kết luận
- Cả 6/6 mô hình có giám sát và `Spherical K-Means` đều cải thiện rõ trên Test sau nâng cấp Mức 1 bám sát giáo trình IT3190; `XGBoost` (`0.7510`), `LogisticRegression` (`0.7462`) và `LinearSVM` (`0.7443`, `1.36s`) là các lựa chọn tối ưu theo từng mục tiêu.
