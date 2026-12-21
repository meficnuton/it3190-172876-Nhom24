"""Kiểm tra nhanh toàn bộ quy trình cốt lõi của đồ án UIT-VSFC (IT3190)."""

from __future__ import annotations

from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.data_loader import load_processed_data
from src.mining import build_sentiment_transactions, mine_sentiment_rules
from src.predict import SentimentPredictor
from src.preprocess import preprocess_for_ml


def test_dataset_splits_and_columns() -> None:
    tr, va, te = load_processed_data()
    assert len(tr) == 11426
    assert len(va) == 1583
    assert len(te) == 3166
    for df in (tr, va, te):
        assert {"sentence", "text_for_ml", "text_for_mining", "sentiment", "topic"}.issubset(df.columns)
        assert not df["text_for_ml"].isna().any()


def test_preprocess_preserves_negation_and_cleans_noise() -> None:
    s = "Thầy wwzjwz12 giảng không tốt colonsad"
    cleaned = preprocess_for_ml(s)
    assert "không" in cleaned
    assert "wzjwz" not in cleaned
    assert "buồn" in cleaned


def test_mlxtend_fpgrowth_mining() -> None:
    tr, _, _ = load_processed_data()
    tx = build_sentiment_transactions(tr.head(500), max_vocab=100)
    rules = mine_sentiment_rules(tx, min_support=0.02, min_confidence=0.6, min_lift=1.1)
    assert not rules.empty
    assert set(["antecedents_str", "target_sentiment", "support", "confidence", "lift"]).issubset(rules.columns)


def test_predictor_loads_all_six_models_and_handles_edge_cases() -> None:
    predictor = SentimentPredictor()
    models = predictor.available_models()
    assert len(models) == 6
    assert set(models) == {
        "MultinomialNB",
        "LogisticRegression",
        "LinearSVM",
        "RandomForest",
        "XGBoost",
        "MLP",
    }
    res_all = predictor.predict_all("Thầy giảng nhiệt tình nhưng phòng máy nóng colonsad")
    assert len(res_all) == 6
    for r in res_all:
        assert r["label_en"] in {"Negative", "Neutral", "Positive"}
        assert abs(sum(r["probabilities"].values()) - 1.0) < 0.02

    # Kiểm tra đầu vào rỗng/dấu câu không gây sập
    empty_res = predictor.predict_one("   ... !!! ")
    assert empty_res["is_empty_input"] is True
    kw = predictor.explain_keywords("Thầy giảng rất nhiệt tình")
    assert isinstance(kw, list) and len(kw) > 0
