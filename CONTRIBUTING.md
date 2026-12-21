# Quy chuẩn Phối hợp & Nghiệm thu Code (BTL UIT-VSFC)

Để cả 5 thành viên ghép code và số liệu vào Báo cáo một cách trơn tru, tuân thủ tuyệt đối **phạm vi môn Học máy và Khai phá dữ liệu** (4 mô hình cốt lõi: `LogisticRegression`, `RandomForest`, `XGBoost`, `MLP` + Khai phá luật kết hợp FP-Growth & K-Means thuần trực quan hóa), mọi thành viên **bắt buộc tuân thủ 5 quy tắc** dưới đây:

---

## 1. Chỉ dùng dữ liệu chuẩn đã khóa cứng (2 nhánh tiền xử lý)
* **BẮT BUỘC** tải dữ liệu ở ô đầu tiên của Notebook thông qua hàm dùng chung:
  ```python
  from src.data_loader import load_processed_data
  train_df, val_df, test_df = load_processed_data()
  ```
* **NGHIÊM CẤM** tự đọc file CSV ngoài, tự gọi `train_test_split`, hoặc xóa bớt dòng của `val_df` (1,583 câu) và `test_df` (3,166 câu).
* Chọn đúng cột văn bản cho bài toán của bạn:
  * **Học máy cổ điển & Mạng Nơ-ron cơ bản MLP** (LogisticRegression, RandomForest, XGBoost, MLP): dùng cột `text_for_ml`.
  * **Khai phá dữ liệu** (Luật kết hợp FP-Growth, K-Means/LSA/t-SNE thuần khám phá, WordCloud): dùng cột `text_for_mining`.

## 2. Chống Rò rỉ Dữ liệu (No Data Leakage – Giảng viên hỏi rất kỹ!)
* Mọi bộ trích xuất đặc trưng (`CountVectorizer`, `TfidfVectorizer`, `TruncatedSVD`, `SelectKBest`, `Word2Vec`) chỉ được `.fit_transform(...)` trên **`train_df`** (hoặc trong từng Fold huấn luyện của 5-Fold Stratified CV). Trên `val_df` và `test_df` chỉ được gọi **`.transform(...)`**.
* Các kỹ thuật cân bằng dữ liệu (`SMOTE`, `RandomOverSampler`) **chỉ được chạy trên tập Train**, tuyệt đối không chạm vào Validation hay Test.
* Tinh chỉnh siêu tham số (`C`, `alpha`, `max_depth`, `n_estimators`...) dựa trên điểm `Macro-F1` của tập **`validation`** và đánh giá độ bền vững qua **5-Fold Stratified CV trên Train**. Tập **`test`** chỉ chạy chốt số liệu đúng 1 lần ở bước cuối cùng.

## 3. Chấm điểm qua đúng 1 hàm chuẩn duy nhất
* Mọi mô hình phân loại trong bộ **4 mô hình cốt lõi** đều phải chấm điểm bằng hàm khóa sẵn trong `src/evaluate.py`:
  ```python
  from src.evaluate import save_evaluation_result

  save_evaluation_result(
      model_name="LogisticRegression",
      split="test",
      y_true=test_df["sentiment"],
      y_pred=y_pred_test,
      extra_info={"family": "Tuyến tính Softmax + AddChi2(2)", "member": "TV4"},
      save_cm=True,
  )
  ```
* Hàm này sẽ tự động sinh file `.json` vào `results/` và ảnh Confusion Matrix đồng bộ màu sắc vào `reports/figures/`.

## 4. Tự kiểm tra bằng Script tự động trước khi nộp bài
Trước khi gửi file `.ipynb` cho nhóm trưởng:
1. Trong Jupyter / VS Code, bấm **`Restart Kernel and Run All Cells`** để số thứ tự ô chạy sạch tuần tự `[1], [2], [3]...` không có ô lỗi đỏ.
2. Chạy lệnh kiểm tra tự động ở Terminal:
   ```bash
   python scripts/audit_submission.py notebooks/<ten_file_cua_ban>.ipynb
   ```
   *(Script phải báo `[PASS]` không cảnh báo Data Leakage).*

## 5. Kèm "3 Gạch đầu dòng nghiệm thu" khi gửi bài vào nhóm
Khi nộp kết quả lên nhóm chat, nhắn kèm đúng 3 ý ngắn để ghép thẳng vào Phụ lục Báo cáo & chuẩn bị bảo vệ:
1. **Điểm số tốt nhất:** `Macro-F1` (Validation, 5-Fold CV Mean±Std, Test) và riêng `F1 lớp Neutral` đạt bao nhiêu?
2. **Phát hiện chính:** Tham số, không gian đặc trưng hoặc bước xử lý nào giúp cải thiện kết quả rõ rệt nhất?
3. **Ví dụ thực tế:** Trích ra 2–3 luật kết hợp thú vị nhất (TV3) hoặc 2 câu cụ thể mô hình dự đoán đúng/sai đáng chú ý nhất (TV1, TV2, TV4, TV5).
