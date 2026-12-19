"""
Module đánh giá mô hình phân loại cảm xúc UIT-VSFC.

Chức năng:
- Tính Accuracy, Macro-F1, Weighted-F1.
- Tính Precision, Recall, F1-score cho từng lớp.
- Tạo và lưu Confusion Matrix.
- Lưu kết quả đánh giá thành JSON trong thư mục results/.

Quy ước nhãn:
    0: Negative
    1: Neutral
    2: Positive
"""

import json
import re
from pathlib import Path
from typing import Any, Dict

import matplotlib.pyplot as plt
import numpy as np

from sklearn.metrics import (
    accuracy_score,
    classification_report,
    confusion_matrix,
    f1_score,
)

from src.config import (
    FIGURES_DIR,
    RESULTS_DIR,
    SENTIMENT_ID2LABEL,
    SENTIMENT_VI_LABELS,
)


# ============================================================
# 1. CẤU HÌNH CHUNG
# ============================================================

# Giữ thứ tự nhãn cố định cho mọi mô hình.
LABEL_IDS = [0, 1, 2]

LABEL_NAMES = [
    SENTIMENT_ID2LABEL[label_id]
    for label_id in LABEL_IDS
]

LABEL_NAMES_VI = [
    SENTIMENT_VI_LABELS[label_id]
    for label_id in LABEL_IDS
]

# Ánh xạ tên mô hình sang tên file chuẩn của nhóm.
MODEL_FILE_NAMES = {
    "multinomialnb": "multinomialnb",
    "naivebayes": "multinomialnb",
    "logisticregression": "logisticregression",
    "logisticreg": "logisticregression",
    "linearsvm": "linearsvm",
    "svm": "linearsvm",
}


# ============================================================
# 2. CHUẨN HÓA TÊN FILE
# ============================================================

def _normalize_model_name(model_name: str) -> str:
    """
    Chuyển tên mô hình thành tên file thống nhất.

    Ví dụ:
        MultinomialNB -> multinomialnb
        LogisticRegression -> logisticregression
        LinearSVM -> linearsvm
    """

    if not isinstance(model_name, str) or not model_name.strip():
        raise ValueError("model_name phải là chuỗi không rỗng.")

    # Chuyển thành chữ thường và bỏ ký tự đặc biệt.
    normalized = re.sub(
        r"[^a-z0-9]",
        "",
        model_name.lower()
    )

    # Ưu tiên các tên chuẩn đã quy định.
    if normalized in MODEL_FILE_NAMES:
        return MODEL_FILE_NAMES[normalized]

    # Trường hợp tên mô hình có thêm hậu tố.
    if "multinomialnb" in normalized:
        return "multinomialnb"

    if "logisticregression" in normalized:
        return "logisticregression"

    if "linearsvm" in normalized:
        return "linearsvm"

    # Nếu là mô hình khác, dùng tên đã chuẩn hóa.
    return normalized


# ============================================================
# 3. KIỂM TRA DỮ LIỆU ĐẦU VÀO
# ============================================================

def _validate_inputs(y_true, y_pred, split: str):
    """
    Kiểm tra nhãn thật, nhãn dự đoán và tập dữ liệu.

    Chỉ chấp nhận split = validation hoặc test.
    """

    if split not in {"validation", "test"}:
        raise ValueError(
            "split chỉ được nhận 'validation' hoặc 'test'."
        )

    y_true = np.asarray(y_true)
    y_pred = np.asarray(y_pred)

    if y_true.ndim != 1 or y_pred.ndim != 1:
        raise ValueError("y_true và y_pred phải là mảng 1 chiều.")

    if len(y_true) == 0:
        raise ValueError("Không thể đánh giá tập dữ liệu rỗng.")

    if len(y_true) != len(y_pred):
        raise ValueError(
            "y_true và y_pred phải có cùng số lượng phần tử."
        )

    valid_labels = set(LABEL_IDS)

    true_labels = set(np.unique(y_true).tolist())
    pred_labels = set(np.unique(y_pred).tolist())

    if not true_labels.issubset(valid_labels):
        raise ValueError(
            f"Nhãn thật không hợp lệ: {true_labels}"
        )

    if not pred_labels.issubset(valid_labels):
        raise ValueError(
            f"Nhãn dự đoán không hợp lệ: {pred_labels}"
        )

    return y_true.astype(int), y_pred.astype(int)


# ============================================================
# 4. TÍNH CÁC CHỈ SỐ ĐÁNH GIÁ
# ============================================================

def calculate_metrics(y_true, y_pred) -> Dict[str, Any]:
    """
    Tính các chỉ số đánh giá mô hình.

    Chỉ số tổng hợp:
        - Accuracy
        - Macro-F1
        - Weighted-F1

    Chỉ số từng lớp:
        - Precision
        - Recall
        - F1-score
        - Support
    """

    y_true = np.asarray(y_true)
    y_pred = np.asarray(y_pred)

    # Classification report chứa precision, recall, f1-score,
    # support của từng lớp.
    report = classification_report(
        y_true,
        y_pred,
        labels=LABEL_IDS,
        target_names=LABEL_NAMES,
        output_dict=True,
        zero_division=0,
    )

    per_class = {}

    for label_id, label_name in zip(LABEL_IDS, LABEL_NAMES):
        class_result = report[label_name]

        per_class[label_name] = {
            "precision": float(class_result["precision"]),
            "recall": float(class_result["recall"]),
            "f1_score": float(class_result["f1-score"]),
            "support": int(class_result["support"]),
        }

    metrics = {
        "accuracy": float(
            accuracy_score(y_true, y_pred)
        ),
        "macro_f1": float(
            f1_score(
                y_true,
                y_pred,
                labels=LABEL_IDS,
                average="macro",
                zero_division=0,
            )
        ),
        "weighted_f1": float(
            f1_score(
                y_true,
                y_pred,
                labels=LABEL_IDS,
                average="weighted",
                zero_division=0,
            )
        ),
        "per_class": per_class,
        "neutral_f1": float(
            per_class["Neutral"]["f1_score"]
        ),
        "neutral_recall": float(
            per_class["Neutral"]["recall"]
        ),
    }

    return metrics


# ============================================================
# 5. VẼ CONFUSION MATRIX
# ============================================================

def _save_confusion_matrix(
    y_true,
    y_pred,
    model_name: str,
    split: str,
    file_name: str,
) -> Path:
    """
    Vẽ và lưu Confusion Matrix.

    Trục dọc: nhãn thực tế.
    Trục ngang: nhãn dự đoán.

    Chỉ lưu hình cho tập Test để tuân thủ danh sách
    file của Lượt 3 trong kế hoạch nhóm.
    """

    cm = confusion_matrix(
        y_true,
        y_pred,
        labels=LABEL_IDS,
    )

    fig, ax = plt.subplots(figsize=(7, 6))

    image = ax.imshow(
        cm,
        interpolation="nearest",
        cmap="Blues",
    )

    fig.colorbar(image, ax=ax)

    ax.set(
        xticks=np.arange(len(LABEL_NAMES_VI)),
        yticks=np.arange(len(LABEL_NAMES_VI)),
        xticklabels=LABEL_NAMES_VI,
        yticklabels=LABEL_NAMES_VI,
        xlabel="Nhãn dự đoán",
        ylabel="Nhãn thực tế",
        title=f"Confusion Matrix - {model_name} ({split})",
    )

    # Ghi số lượng mẫu vào từng ô.
    threshold = cm.max() / 2.0 if cm.size else 0

    for row in range(cm.shape[0]):
        for col in range(cm.shape[1]):
            ax.text(
                col,
                row,
                format(cm[row, col], "d"),
                ha="center",
                va="center",
                color=(
                    "white"
                    if cm[row, col] > threshold
                    else "black"
                ),
            )

    fig.tight_layout()

    output_path = FIGURES_DIR / file_name

    FIGURES_DIR.mkdir(
        parents=True,
        exist_ok=True,
    )

    fig.savefig(
        output_path,
        dpi=300,
        bbox_inches="tight",
    )

    plt.close(fig)

    return output_path


# ============================================================
# 6. HÀM ĐÁNH GIÁ VÀ LƯU KẾT QUẢ
# ============================================================

def evaluate_and_save(
    y_true,
    y_pred,
    model_name: str,
    split: str,
    member_name: str = "TV4",
    notes: str = "",
) -> Dict[str, Any]:
    """
    Đánh giá mô hình và lưu kết quả ra file.

    Parameters
    ----------
    y_true:
        Nhãn thực tế.

    y_pred:
        Nhãn dự đoán.

    model_name:
        Tên mô hình, ví dụ:
        MultinomialNB, LogisticRegression, LinearSVM.

    split:
        Tập đánh giá: validation hoặc test.

    member_name:
        Thành viên thực hiện, mặc định TV4.

    notes:
        Ghi chú cấu hình mô hình.

    Returns
    -------
    dict:
        Kết quả đánh giá gồm các chỉ số và đường dẫn file.
    """

    # 1. Kiểm tra dữ liệu.
    y_true, y_pred = _validate_inputs(
        y_true,
        y_pred,
        split,
    )

    # 2. Chuẩn hóa tên mô hình.
    model_file_name = _normalize_model_name(model_name)

    # 3. Tính các chỉ số.
    metrics = calculate_metrics(
        y_true,
        y_pred,
    )

    # 4. Tạo Confusion Matrix.
    cm = confusion_matrix(
        y_true,
        y_pred,
        labels=LABEL_IDS,
    )

    # 5. Tạo cấu trúc JSON.
    result = {
        "model_name": model_name,
        "model_file_name": model_file_name,
        "member_name": member_name,
        "split": split,
        "notes": notes,
        "n_samples": int(len(y_true)),
        "labels": {
            str(label_id): LABEL_NAMES[index]
            for index, label_id in enumerate(LABEL_IDS)
        },
        "metrics": metrics,
        "confusion_matrix": cm.tolist(),
    }

    # 6. Lưu JSON theo đúng tên quy định của nhóm.
    RESULTS_DIR.mkdir(
        parents=True,
        exist_ok=True,
    )

    json_file_name = (
        f"{split}_{model_file_name}.json"
    )

    json_path = RESULTS_DIR / json_file_name

    with open(
        json_path,
        "w",
        encoding="utf-8",
    ) as file:
        json.dump(
            result,
            file,
            ensure_ascii=False,
            indent=4,
        )

    # 7. Chỉ tạo hình Confusion Matrix cho Test.
    figure_path = None

    if split == "test":
        figure_file_name = (
            f"cm_test_{model_file_name}.png"
        )

        figure_path = _save_confusion_matrix(
            y_true=y_true,
            y_pred=y_pred,
            model_name=model_name,
            split=split,
            file_name=figure_file_name,
        )

    # 8. In kết quả ra Terminal.
    print("=" * 60)
    print(f"MODEL       : {model_name}")
    print(f"SPLIT       : {split}")
    print(f"MEMBER      : {member_name}")
    print(f"SAMPLES     : {len(y_true)}")
    print("-" * 60)
    print(f"Accuracy    : {metrics['accuracy']:.4f}")
    print(f"Macro-F1    : {metrics['macro_f1']:.4f}")
    print(f"Weighted-F1 : {metrics['weighted_f1']:.4f}")
    print(f"Neutral F1  : {metrics['neutral_f1']:.4f}")
    print(f"Neutral Rec : {metrics['neutral_recall']:.4f}")
    print("-" * 60)
    print(f"JSON saved  : {json_path}")

    if figure_path is not None:
        print(f"Figure saved: {figure_path}")

    print("=" * 60)

    return result