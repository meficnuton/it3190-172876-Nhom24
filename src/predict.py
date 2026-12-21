"""
Giao diện dự đoán cảm xúc thống nhất cho cả 4 mô hình sklearn/XGBoost trong `models/models_bundle.joblib`.
Hỗ trợ dùng trực tiếp từ Python (Streamlit Web Demo) hoặc dòng lệnh (CLI):
    python -m src.predict --model all "Thầy giảng rất nhiệt tình nhưng phòng máy hơi nóng colonsad"
"""

from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any, Sequence

import joblib
import numpy as np

from src.config import MODELS_DIR, SENTIMENT_ID2LABEL, SENTIMENT_VI_LABELS
from src.preprocess import preprocess_for_ml

BUNDLE_PATH: Path = MODELS_DIR / "models_bundle.joblib"


class SentimentPredictor:
    """Lớp trung tâm nạp 4 mô hình, thực hiện dự đoán và giải thích từ khóa đóng góp."""

    def __init__(self, bundle_path: Path | None = None) -> None:
        self.bundle_path: Path = bundle_path or BUNDLE_PATH
        self.models: dict[str, Any] = {}
        self.best_model_name: str | None = None
        self.metadata: dict[str, Any] = {}
        self.load_models()

    def load_models(self) -> None:
        """Nạp bộ 4 pipeline đã huấn luyện từ `models/models_bundle.joblib`."""
        if not self.bundle_path.exists():
            self.models = {}
            self.best_model_name = None
            return
        bundle = joblib.load(self.bundle_path)
        self.models = dict(bundle.get("models", {}))
        self.best_model_name = bundle.get("best_model_name") or (
            next(iter(self.models)) if self.models else None
        )
        self.metadata = dict(bundle.get("metadata", {}))

    def available_models(self) -> list[str]:
        """Trả về danh sách tên các mô hình đang sẵn sàng."""
        return list(self.models.keys())

    def _resolve_model(self, model_name: str | None = None) -> tuple[str, Any]:
        if not self.models:
            raise FileNotFoundError(
                f"Chưa tìm thấy file mô hình tại `{self.bundle_path}`. Hãy chạy lại các notebook 03–05."
            )
        target = model_name or self.best_model_name or next(iter(self.models))
        if target not in self.models:
            # Cho phép khớp không phân biệt hoa thường
            lower_map = {k.lower(): k for k in self.models}
            if target.lower() in lower_map:
                target = lower_map[target.lower()]
            else:
                raise KeyError(f"Không tìm thấy mô hình `{target}`. Các mô hình có sẵn: {self.available_models()}")
        return target, self.models[target]

    @staticmethod
    def _empty_result(raw_text: str, model_name: str) -> dict[str, Any]:
        return {
            "model_name": model_name,
            "raw_text": raw_text,
            "clean_text": "",
            "label_id": 1,
            "label_en": SENTIMENT_ID2LABEL[1],
            "label_vi": SENTIMENT_VI_LABELS[1],
            "confidence": 0.0,
            "probabilities": {SENTIMENT_ID2LABEL[i]: round(1 / 3, 4) for i in (0, 1, 2)},
            "is_empty_input": True,
        }

    def predict_one(self, text: str, model_name: str | None = None) -> dict[str, Any]:
        """Tiền xử lý và dự đoán cảm xúc + xác suất hậu nghiệm cho 1 câu phản hồi."""
        resolved_name, pipe = self._resolve_model(model_name)
        raw = "" if text is None else str(text)
        clean = preprocess_for_ml(raw)
        if not clean.strip():
            return self._empty_result(raw, resolved_name)

        probs = pipe.predict_proba([clean])[0]
        pred_id = int(np.argmax(probs))
        return {
            "model_name": resolved_name,
            "raw_text": raw,
            "clean_text": clean,
            "label_id": pred_id,
            "label_en": SENTIMENT_ID2LABEL[pred_id],
            "label_vi": SENTIMENT_VI_LABELS[pred_id],
            "confidence": round(float(probs[pred_id]), 4),
            "probabilities": {
                SENTIMENT_ID2LABEL[i]: round(float(probs[i]), 4) for i in (0, 1, 2)
            },
            "is_empty_input": False,
        }

    def predict_all(self, text: str) -> list[dict[str, Any]]:
        """Dự đoán đồng thời 1 câu trên toàn bộ các mô hình đang nạp."""
        return [self.predict_one(text, model_name=name) for name in self.available_models()]

    def predict_batch(self, texts: Sequence[str], model_name: str | None = None) -> list[dict[str, Any]]:
        """Dự đoán nhanh theo lô (vectorized) cho danh sách nhiều câu phản hồi."""
        resolved_name, pipe = self._resolve_model(model_name)
        raw_list = ["" if t is None else str(t) for t in texts]
        clean_list = [preprocess_for_ml(t) for t in raw_list]
        non_empty_idx = [i for i, c in enumerate(clean_list) if c.strip()]

        results: list[dict[str, Any]] = [
            self._empty_result(raw_list[i], resolved_name) for i in range(len(raw_list))
        ]
        if not non_empty_idx:
            return results

        probs_mat = pipe.predict_proba([clean_list[i] for i in non_empty_idx])
        for row_idx, probs in zip(non_empty_idx, probs_mat):
            pred_id = int(np.argmax(probs))
            results[row_idx] = {
                "model_name": resolved_name,
                "raw_text": raw_list[row_idx],
                "clean_text": clean_list[row_idx],
                "label_id": pred_id,
                "label_en": SENTIMENT_ID2LABEL[pred_id],
                "label_vi": SENTIMENT_VI_LABELS[pred_id],
                "confidence": round(float(probs[pred_id]), 4),
                "probabilities": {
                    SENTIMENT_ID2LABEL[i]: round(float(probs[i]), 4) for i in (0, 1, 2)
                },
                "is_empty_input": False,
            }
        return results

    def explain_keywords(
        self,
        text: str,
        model_name: str | None = None,
        top_k: int = 6,
    ) -> list[dict[str, Any]]:
        """
        Giải thích mức độ đóng góp của từng từ khóa trong câu đối với nhãn được dự đoán:
        - Mô hình tuyến tính / Naive Bayes: tính đóng góp nội tại từ trọng số `coef_` / `feature_log_prob_`.
        - Mô hình cây / MLP: đo độ sụt giảm xác suất khi che từng từ (Leave-One-Token-Out).
        """
        res = self.predict_one(text, model_name=model_name)
        if res["is_empty_input"]:
            return []

        resolved_name, pipe = self._resolve_model(model_name)
        clean = res["clean_text"]
        pred_id = res["label_id"]

        # Thử giải thích nội tại CHỈ khi pipeline là 2 bước trực tiếp (tfidf -> clf)
        # và số chiều trọng số khớp tuyệt đối số cột TF-IDF (tránh đọc sai lát cắt khi có AdditiveChi2Sampler / SelectKBest)
        if (
            hasattr(pipe, "named_steps")
            and len(pipe.named_steps) == 2
            and "tfidf" in pipe.named_steps
            and "clf" in pipe.named_steps
        ):
            vec = pipe.named_steps["tfidf"]
            clf = pipe.named_steps["clf"]
            x_vec = vec.transform([clean])
            feat_names = vec.get_feature_names_out()
            nz_cols = x_vec.nonzero()[1]

            weights: np.ndarray | None = None
            if hasattr(clf, "coef_") and clf.coef_.shape[0] == 3:
                weights = clf.coef_[pred_id]
            elif hasattr(clf, "feature_log_prob_"):
                other = [c for c in (0, 1, 2) if c != pred_id]
                weights = clf.feature_log_prob_[pred_id] - np.mean(clf.feature_log_prob_[other], axis=0)
            elif hasattr(clf, "calibrated_classifiers_"):
                coefs = [
                    cc.estimator.coef_[pred_id]
                    for cc in clf.calibrated_classifiers_
                    if hasattr(cc.estimator, "coef_")
                ]
                if coefs:
                    weights = np.mean(coefs, axis=0)

            if weights is not None and len(weights) == x_vec.shape[1] and len(nz_cols) > 0:
                items = []
                for col in nz_cols:
                    score = float(x_vec[0, col] * weights[col])
                    items.append({"token": str(feat_names[col]), "score": round(score, 4)})
                items.sort(key=lambda d: abs(d["score"]), reverse=True)
                return items[:top_k]

        # Phương pháp tổng quát cho Ensemble & MLP: Leave-One-Token-Out
        tokens = clean.split()
        if not tokens:
            return []
        base_prob = float(pipe.predict_proba([clean])[0][pred_id])
        seen: set[str] = set()
        items = []
        for idx, tok in enumerate(tokens):
            if tok in seen:
                continue
            seen.add(tok)
            masked = " ".join(t for j, t in enumerate(tokens) if j != idx) or "ẩn"
            masked_prob = float(pipe.predict_proba([masked])[0][pred_id])
            items.append({"token": tok, "score": round(base_prob - masked_prob, 4)})
        items.sort(key=lambda d: abs(d["score"]), reverse=True)
        return items[:top_k]


def main() -> None:
    parser = argparse.ArgumentParser(description="Dự đoán cảm xúc UIT-VSFC (4 mô hình)")
    parser.add_argument("text", type=str, help="Câu phản hồi sinh viên cần phân tích")
    parser.add_argument("--model", type=str, default="all", help="Tên mô hình hoặc 'all'")
    args = parser.parse_args()

    predictor = SentimentPredictor()
    if args.model.lower() == "all":
        outputs = predictor.predict_all(args.text)
        print(json.dumps(outputs, ensure_ascii=False, indent=2))
    else:
        out = predictor.predict_one(args.text, model_name=args.model)
        out["top_keywords"] = predictor.explain_keywords(args.text, model_name=args.model)
        print(json.dumps(out, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
