"""
Ứng dụng Web Demo Phân tích Cảm xúc Phản hồi Sinh viên (UIT-VSFC) — 3 Tab Trực quan:
  - Tab 1: Dự đoán 1 câu phản hồi, giải thích từ khóa đóng góp & so sánh đồng thời 6 mô hình.
  - Tab 2: Bảng xếp hạng & biểu đồ hiệu năng thực nghiệm đọc từ `results/*.json`.
  - Tab 3: Dự đoán hàng loạt từ file CSV khảo sát sinh viên.

Chạy từ thư mục gốc:
    streamlit run app/streamlit_app.py
"""

from __future__ import annotations

from io import StringIO
from pathlib import Path
import sys

import pandas as pd
import streamlit as st

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.evaluate import load_leaderboard
from src.predict import SentimentPredictor


def _read_survey_csv(uploaded_file) -> pd.DataFrame:
    """Đọc an toàn file CSV (hỗ trợ UTF-8/BOM, UTF-16, cp1258 và dấu `,` / `;` / Tab)."""
    raw_bytes: bytes = uploaded_file.getvalue()
    if not raw_bytes or not raw_bytes.strip():
        raise ValueError("File CSV tải lên đang rỗng.")

    decoded: str | None = None
    for enc in ("utf-8-sig", "utf-16", "cp1258", "cp1252"):
        try:
            cand = raw_bytes.decode(enc)
            if "\x00" not in cand or enc == "utf-16":
                decoded = cand
                break
        except UnicodeDecodeError:
            continue
    if decoded is None:
        raise ValueError("Không đọc được bảng mã file CSV (hỗ trợ UTF-8, UTF-16, cp1258).")

    df = pd.read_csv(StringIO(decoded))
    if "sentence" not in df.columns and len(df.columns) == 1:
        first_line = decoded.splitlines()[0] if decoded.splitlines() else ""
        for sep in (";", "\t"):
            if sep in first_line:
                alt = pd.read_csv(StringIO(decoded), sep=sep)
                if "sentence" in [str(c).strip() for c in alt.columns]:
                    df = alt
                    break
    df.columns = [str(c).strip() for c in df.columns]
    return df


st.set_page_config(
    page_title="UIT-VSFC Sentiment Analysis (IT3190)",
    page_icon="🎓",
    layout="wide",
)

st.title("🎓 Hệ thống Phân tích Cảm xúc Phản hồi Sinh viên (UIT-VSFC)")
st.caption(
    "Đồ án IT3190 — Nhập môn Học máy và Khai phá dữ liệu | "
    "6 Mô hình: MultinomialNB, LogisticRegression, LinearSVM, RandomForest, XGBoost & sklearn MLP"
)


@st.cache_resource
def get_predictor() -> SentimentPredictor:
    return SentimentPredictor()


predictor = get_predictor()
models_list = predictor.available_models()

with st.sidebar:
    st.header("⚙️ Thông tin Mô hình")
    if models_list:
        st.success(f"Đã nạp sẵn {len(models_list)} mô hình từ `models_bundle.joblib`")
        for m in models_list:
            tag = " ⭐" if m == predictor.best_model_name else ""
            st.write(f"- `{m}`{tag}")
    else:
        st.error("Chưa tìm thấy `models/models_bundle.joblib`. Hãy chạy lại Notebook 03–05.")
    if st.button("🔄 Nạp lại mô hình"):
        st.cache_resource.clear()
        st.rerun()

tab1, tab2, tab3 = st.tabs([
    "💬 Dự đoán & So sánh 6 Mô hình",
    "🏆 Bảng Xếp hạng Thực nghiệm",
    "📂 Dự đoán Hàng loạt (CSV)",
])

SAMPLE_SENTENCES = {
    "Khen giảng viên": "Thầy giảng rất nhiệt tình dễ hiểu và luôn quan tâm sinh viên colonsmile",
    "Chê cơ sở vật chất": "Phòng thực hành máy chiếu bị mờ , điều hòa quá nóng colonsad",
    "Trung tính": "Ngoài ra , các mặt còn lại em không có ý kiến .",
    "Câu ghép / Phủ định": "Thầy hướng dẫn thực hành rất không tốt nhưng giáo trình khá ổn .",
}

with tab1:
    st.subheader("Thử nghiệm dự đoán trực tiếp & Giải thích từ khóa đóng góp")
    col_btns = st.columns(4)
    for col, (btn_label, sample_txt) in zip(col_btns, SAMPLE_SENTENCES.items()):
        if col.button(btn_label, use_container_width=True):
            st.session_state["input_sentence"] = sample_txt

    default_text = st.session_state.get(
        "input_sentence",
        "Thầy giảng rất nhiệt tình dễ hiểu nhưng phòng máy hơi nóng colonsad",
    )
    user_text = st.text_area("Nhập câu phản hồi sinh viên:", value=default_text, height=85)

    if models_list:
        default_idx = models_list.index(predictor.best_model_name) if predictor.best_model_name in models_list else 0
        selected_model = st.selectbox("Chọn mô hình phân tích chi tiết:", models_list, index=default_idx)

        if st.button("🚀 Phân tích cảm xúc", type="primary"):
            res = predictor.predict_one(user_text, model_name=selected_model)
            st.caption(f"Chuỗi sau tiền xử lý (`text_for_ml`): `{res['clean_text']}`")

            c1, c2, c3 = st.columns([1.2, 1.4, 1.6])
            with c1:
                st.metric("Dự đoán", f"{res['label_vi']} ({res['label_en']})", f"Độ tin cậy: {res['confidence']*100:.1f}%")
            with c2:
                prob_df = pd.DataFrame({
                    "Cảm xúc": list(res["probabilities"].keys()),
                    "Xác suất": list(res["probabilities"].values()),
                }).set_index("Cảm xúc")
                st.bar_chart(prob_df, height=190)
            with c3:
                kw = predictor.explain_keywords(user_text, model_name=selected_model, top_k=6)
                if kw:
                    kw_df = pd.DataFrame(kw).rename(columns={"token": "Từ khóa", "score": "Đóng góp"})
                    st.dataframe(kw_df, use_container_width=True, hide_index=True, height=190)
                else:
                    st.info("Không đủ từ khóa có nghĩa để giải thích.")

            st.markdown("#### Đối chiếu đồng thời cả 6 mô hình trên cùng câu trên")
            all_rows = []
            for r in predictor.predict_all(user_text):
                all_rows.append({
                    "Mô hình": r["model_name"],
                    "Dự đoán": f"{r['label_vi']} ({r['label_en']})",
                    "Độ tin cậy": f"{r['confidence']*100:.1f}%",
                    "P(Negative)": r["probabilities"]["Negative"],
                    "P(Neutral)": r["probabilities"]["Neutral"],
                    "P(Positive)": r["probabilities"]["Positive"],
                })
            st.dataframe(pd.DataFrame(all_rows), use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Bảng Tổng sắp Thực nghiệm Chính thức (Tập Test — 3,166 câu)")
    test_lb = load_leaderboard("test")
    val_lb = load_leaderboard("validation")
    if test_lb.empty:
        st.info("Chưa có dữ liệu bảng xếp hạng trong `results/`. Hãy chạy Notebooks 03–05.")
    else:
        if not val_lb.empty:
            merged = test_lb.merge(
                val_lb[["Model", "Macro-F1"]].rename(columns={"Macro-F1": "Val Macro-F1"}),
                on="Model",
                how="left",
            )
        else:
            merged = test_lb
        st.dataframe(merged, use_container_width=True, hide_index=True)

        c_chart1, c_chart2 = st.columns(2)
        with c_chart1:
            st.markdown("**Test Macro-F1 vs F1 (Neutral)**")
            st.bar_chart(merged.set_index("Model")[["Macro-F1", "F1 (Neu)"]])
        with c_chart2:
            st.markdown("**Thời gian huấn luyện (giây)**")
            if "Train Time (s)" in merged.columns:
                st.bar_chart(merged.set_index("Model")[["Train Time (s)"]])

with tab3:
    st.subheader("Dự đoán Hàng loạt từ File CSV Khảo sát Sinh viên")
    st.write("File CSV cần có cột `sentence` chứa nội dung phản hồi.")
    uploaded = st.file_uploader("Chọn file CSV:", type=["csv"])
    if uploaded is not None and models_list:
        try:
            df_in = _read_survey_csv(uploaded)
            if "sentence" not in df_in.columns:
                st.error(f"Không thấy cột `sentence`. Các cột hiện có: {list(df_in.columns)}")
            else:
                batch_model = st.selectbox("Mô hình chạy lô:", models_list, key="batch_model")
                preds = predictor.predict_batch(df_in["sentence"].tolist(), model_name=batch_model)
                df_out = df_in.copy()
                df_out["predicted_sentiment"] = [p["label_en"] for p in preds]
                df_out["predicted_vi"] = [p["label_vi"] for p in preds]
                df_out["confidence"] = [p["confidence"] for p in preds]

                st.success(f"Đã phân tích xong {len(df_out):,} câu bằng `{batch_model}`!")
                st.bar_chart(df_out["predicted_sentiment"].value_counts())
                st.dataframe(df_out.head(20), use_container_width=True)
                st.download_button(
                    "⬇️ Tải file kết quả (.csv)",
                    data=df_out.to_csv(index=False).encode("utf-8-sig"),
                    file_name="uit_vsfc_predictions.csv",
                    mime="text/csv",
                )
        except Exception as exc:
            st.error(f"Lỗi khi xử lý file CSV: {exc}")
