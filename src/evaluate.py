"""
Hàm đánh giá chuẩn hóa cho cả 4 mô hình phân loại cảm xúc UIT-VSFC:
- Tính toán Macro-F1 (thước đo chính), Weighted-F1, Accuracy và F1 từng lớp.
- Lưu biên bản JSON vào `results/` và vẽ Confusion Matrix vào `reports/figures/`.
- Tổng hợp bảng xếp hạng tự động từ các file kết quả JSON.
"""

from __future__ import annotations

from datetime import datetime
import json
import re
from typing import Any, Sequence

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import seaborn as sns
from sklearn.metrics import accuracy_score, confusion_matrix, f1_score

from src.config import EXPECTED_SPLIT_SIZES, FIGURES_DIR, RESULTS_DIR, SENTIMENT_ID2LABEL


def _slugify(name: str) -> str:
    return re.sub(r"[^a-z0-9_]+", "_", name.strip().lower()).strip("_")


def evaluate_predictions(y_true: Sequence[int], y_pred: Sequence[int]) -> dict[str, Any]:
    """Tính đầy đủ các chỉ số đánh giá phân loại 3 lớp cảm xúc."""
    y_t = np.asarray(y_true, dtype=int).ravel()
    y_p = np.asarray(y_pred, dtype=int).ravel()
    f1_each = f1_score(y_t, y_p, labels=[0, 1, 2], average=None, zero_division=0)
    cm = confusion_matrix(y_t, y_p, labels=[0, 1, 2])
    return {
        "accuracy": round(float(accuracy_score(y_t, y_p)), 4),
        "macro_f1": round(float(f1_score(y_t, y_p, average="macro", zero_division=0)), 4),
        "weighted_f1": round(float(f1_score(y_t, y_p, average="weighted", zero_division=0)), 4),
        "f1_negative": round(float(f1_each[0]), 4),
        "f1_neutral": round(float(f1_each[1]), 4),
        "f1_positive": round(float(f1_each[2]), 4),
        "confusion_matrix": cm.tolist(),
    }


def save_evaluation_result(
    model_name: str,
    split: str,
    y_true: Sequence[int],
    y_pred: Sequence[int],
    extra_info: dict[str, Any] | None = None,
    save_cm: bool = True,
) -> dict[str, Any]:
    """
    Kiểm tra kích thước tập dữ liệu, tính chỉ số, lưu JSON vào `results/`
    và (tùy chọn) xuất ảnh Confusion Matrix vào `reports/figures/`.
    """
    if split not in ("validation", "test"):
        raise ValueError(f"`split` chỉ nhận 'validation' hoặc 'test' (nhận được: {split!r}).")

    expected_n = EXPECTED_SPLIT_SIZES[split]
    if len(y_true) != expected_n or len(y_pred) != expected_n:
        raise ValueError(
            f"Tập `{split}` phải có đúng {expected_n} mẫu (y_true={len(y_true)}, y_pred={len(y_pred)})."
        )

    metrics = evaluate_predictions(y_true, y_pred)
    slug = _slugify(model_name)
    fig_path = FIGURES_DIR / f"cm_{split}_{slug}.png"

    if save_cm:
        cm = np.asarray(metrics["confusion_matrix"], dtype=int)
        cm_pct = cm.astype(float) / np.maximum(cm.sum(axis=1, keepdims=True), 1) * 100.0
        annot = np.empty_like(cm, dtype=object)
        for i in range(3):
            for j in range(3):
                annot[i, j] = f"{cm[i, j]}\n({cm_pct[i, j]:.1f}%)"

        fig, ax = plt.subplots(figsize=(5.8, 4.6), dpi=180)
        sns.heatmap(
            cm_pct,
            annot=annot,
            fmt="",
            cmap="Blues",
            vmin=0,
            vmax=100,
            xticklabels=[SENTIMENT_ID2LABEL[i] for i in (0, 1, 2)],
            yticklabels=[SENTIMENT_ID2LABEL[i] for i in (0, 1, 2)],
            cbar_kws={"label": "Tỷ lệ theo nhãn thật (%)"},
            ax=ax,
        )
        ax.set_title(
            f"Confusion Matrix – {model_name} ({split.capitalize()})\n"
            f"Macro-F1: {metrics['macro_f1']:.4f} | Acc: {metrics['accuracy']:.4f}"
        )
        ax.set_xlabel("Nhãn dự đoán")
        ax.set_ylabel("Nhãn thực tế")
        plt.tight_layout()
        fig.savefig(fig_path, dpi=180)
        plt.close(fig)

    record: dict[str, Any] = {
        "model_name": model_name,
        "split": split,
        "timestamp": datetime.now().isoformat(timespec="seconds"),
        "num_samples": expected_n,
        **metrics,
        "figure_path": str(fig_path.relative_to(RESULTS_DIR.parent)) if save_cm else None,
    }
    if extra_info:
        record.update(extra_info)

    out_path = RESULTS_DIR / f"{split}_{slug}.json"
    out_path.write_text(json.dumps(record, ensure_ascii=False, indent=2), encoding="utf-8")

    print(
        f"[{split.upper()}] {model_name:24s} | Macro-F1={metrics['macro_f1']:.4f} | "
        f"Weighted-F1={metrics['weighted_f1']:.4f} | Acc={metrics['accuracy']:.4f} | "
        f"F1(Neu)={metrics['f1_neutral']:.4f}"
    )
    return record


def load_leaderboard(split: str = "test") -> pd.DataFrame:
    """Đọc toàn bộ biên bản `results/{split}_*.json` và sắp xếp theo Macro-F1 giảm dần."""
    rows: list[dict[str, Any]] = []
    for path in sorted(RESULTS_DIR.glob(f"{split}_*.json")):
        data = json.loads(path.read_text(encoding="utf-8"))
        rows.append(
            {
                "Model": data["model_name"],
                "Family": data.get("family", ""),
                "Member": data.get("member", ""),
                "Macro-F1": data["macro_f1"],
                "Weighted-F1": data["weighted_f1"],
                "Accuracy": data["accuracy"],
                "F1 (Neg)": data["f1_negative"],
                "F1 (Neu)": data["f1_neutral"],
                "F1 (Pos)": data["f1_positive"],
                "CV Macro-F1": data.get("cv_macro_f1_mean"),
                "CV Std": data.get("cv_macro_f1_std"),
                "Train Time (s)": data.get("train_time_sec"),
                "Latency (ms/sent)": data.get("latency_ms_per_sent"),
            }
        )
    if not rows:
        return pd.DataFrame()
    return pd.DataFrame(rows).sort_values(by="Macro-F1", ascending=False).reset_index(drop=True)
