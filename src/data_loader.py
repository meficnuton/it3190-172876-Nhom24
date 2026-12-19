"""
Trình tải và khóa cứng bộ dữ liệu UIT-VSFC cho toàn bộ 5 thành viên.
Cách chạy lần đầu (do Nhóm trưởng chạy hoặc tự động chạy khi gọi hàm):
    python -m src.data_loader
"""

from __future__ import annotations

import json
import urllib.request
from pathlib import Path

import pandas as pd

from src.config import (
    EXPECTED_SPLIT_SIZES,
    PROCESSED_DATA_DIR,
    RAW_DATA_DIR,
    SENTIMENT_ID2LABEL,
    TOPIC_ID2LABEL,
)
from src.preprocess import preprocess_dataframe

HF_DATASET_ID = "uitnlp/vietnamese_students_feedback"
HF_PARQUET_API = f"https://huggingface.co/api/datasets/{HF_DATASET_ID}/parquet/default"


def _validate_split_df(
    df: pd.DataFrame,
    split_name: str,
    require_processed_cols: bool = False,
) -> None:
    """Đảm bảo kích thước, nhãn và cột dữ liệu đúng chuẩn UIT-VSFC, chống cắt xén/rò rỉ/chuỗi rỗng."""
    if split_name not in EXPECTED_SPLIT_SIZES:
        raise ValueError(
            f"[LỖI DỮ LIỆU] Tên tập `{split_name}` không hợp lệ (chỉ chấp nhận: {list(EXPECTED_SPLIT_SIZES)})!"
        )
    expected_n = EXPECTED_SPLIT_SIZES[split_name]
    if len(df) != expected_n:
        raise ValueError(
            f"[LỖI DỮ LIỆU] Tập `{split_name}` có {len(df)} dòng, "
            f"không khớp kích thước chuẩn UIT-VSFC ({expected_n} dòng)!"
        )
    required_cols = {"sentence", "sentiment", "topic", "sentiment_label", "topic_label"}
    if require_processed_cols:
        required_cols |= {"text_for_ml", "text_for_mining"}
    missing = required_cols - set(df.columns)
    if missing:
        raise ValueError(f"[LỖI DỮ LIỆU] Tập `{split_name}` thiếu các cột bắt buộc: {missing}")

    if df["sentiment"].isna().any() or not set(df["sentiment"].unique()).issubset(set(SENTIMENT_ID2LABEL)):
        raise ValueError(f"[LỖI DỮ LIỆU] Tập `{split_name}` chứa nhãn `sentiment` ngoài miền {set(SENTIMENT_ID2LABEL)}!")
    if df["topic"].isna().any() or not set(df["topic"].unique()).issubset(set(TOPIC_ID2LABEL)):
        raise ValueError(f"[LỖI DỮ LIỆU] Tập `{split_name}` chứa nhãn `topic` ngoài miền {set(TOPIC_ID2LABEL)}!")

    text_cols_to_check = ["sentence", "sentiment_label", "topic_label"]
    if require_processed_cols:
        text_cols_to_check.extend(["text_for_ml", "text_for_mining"])
    for col in text_cols_to_check:
        if df[col].isna().any() or (df[col].astype(str).str.strip() == "").any():
            raise ValueError(f"[LỖI DỮ LIỆU] Tập `{split_name}` có giá trị null hoặc chuỗi rỗng ở cột `{col}`!")


def download_raw_uit_vsfc(force_download: bool = False) -> dict[str, pd.DataFrame]:
    """
    Tải bộ dữ liệu UIT-VSFC gốc (hỗ trợ cả `datasets` mới >=3.0 qua nhánh Parquet
    lẫn tải trực tiếp qua HuggingFace Parquet API để không bao giờ lỗi `trust_remote_code`).
    """
    raw_files = {split: RAW_DATA_DIR / f"{split}.parquet" for split in EXPECTED_SPLIT_SIZES}
    if not force_download and all(p.exists() for p in raw_files.values()):
        cached_raw = {split: pd.read_parquet(path) for split, path in raw_files.items()}
        for split, df in cached_raw.items():
            _validate_split_df(df, split, require_processed_cols=False)
        return cached_raw

    print(f"[DataLoader] Đang tải bộ dữ liệu chuẩn `{HF_DATASET_ID}`...")
    splits_df: dict[str, pd.DataFrame] = {}

    # Phương án 1: Dùng Hugging Face Parquet API (nhanh, gọn, không phụ thuộc legacy script)
    try:
        req = urllib.request.Request(HF_PARQUET_API, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=30) as resp:
            parquet_urls: dict[str, list[str]] = json.loads(resp.read().decode("utf-8"))

        for split in EXPECTED_SPLIT_SIZES:
            urls = parquet_urls.get(split, [])
            if not urls:
                raise RuntimeError(f"Không tìm thấy URL parquet cho split `{split}`")
            parts = [pd.read_parquet(u) for u in urls]
            splits_df[split] = pd.concat(parts, ignore_index=True)
    except Exception as api_err:
        print(f"[DataLoader] Chuyển sang tải bằng thư viện `datasets` ({api_err})...")
        from datasets import load_dataset

        try:
            ds = load_dataset(HF_DATASET_ID, revision="refs/convert/parquet")
        except Exception:
            ds = load_dataset(HF_DATASET_ID)
        for split in EXPECTED_SPLIT_SIZES:
            splits_df[split] = ds[split].to_pandas()

    # Chuẩn hóa tên cột & kiểm định nghiêm ngặt
    for split, df in splits_df.items():
        df = df[["sentence", "sentiment", "topic"]].copy()
        df["sentiment"] = df["sentiment"].astype(int)
        df["topic"] = df["topic"].astype(int)
        df["sentiment_label"] = df["sentiment"].map(SENTIMENT_ID2LABEL)
        df["topic_label"] = df["topic"].map(TOPIC_ID2LABEL)
        _validate_split_df(df, split)
        df.to_parquet(raw_files[split], index=False)
        splits_df[split] = df

    print("[DataLoader] Đã lưu dữ liệu gốc UIT-VSFC an toàn tại `data/raw/`.")
    return splits_df


def build_processed_dataset(
    force_rebuild: bool = False,
    force_download: bool = False,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Tiền xử lý toàn bộ 3 tập `train`, `validation`, `test` và lưu khóa cứng tại `data/processed/`.
    """
    proc_files = {split: PROCESSED_DATA_DIR / f"{split}.parquet" for split in EXPECTED_SPLIT_SIZES}
    if not force_rebuild and all(p.exists() for p in proc_files.values()):
        train_df = pd.read_parquet(proc_files["train"])
        val_df = pd.read_parquet(proc_files["validation"])
        test_df = pd.read_parquet(proc_files["test"])
        for name, d in [("train", train_df), ("validation", val_df), ("test", test_df)]:
            _validate_split_df(d, name, require_processed_cols=True)
        return train_df, val_df, test_df

    raw_splits = download_raw_uit_vsfc(force_download=force_download)
    processed_splits: dict[str, pd.DataFrame] = {}

    for split, raw_df in raw_splits.items():
        print(f"[Preprocess] Đang xử lý tiếng Việt cho tập `{split}` ({len(raw_df)} câu)...")
        proc_df = preprocess_dataframe(raw_df, text_col="sentence")
        _validate_split_df(proc_df, split, require_processed_cols=True)
        proc_df.to_parquet(proc_files[split], index=False)
        processed_splits[split] = proc_df

    print("[Preprocess] Hoàn tất! Dữ liệu khóa cứng đã sẵn sàng tại `data/processed/`.")
    return (
        processed_splits["train"],
        processed_splits["validation"],
        processed_splits["test"],
    )


def load_processed_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    HÀM DÙNG CHUNG BẮT BUỘC CHO CẢ 5 THÀNH VIÊN.
    Trả về `(train_df, val_df, test_df)` đã kiểm định kích thước chuẩn UIT-VSFC.
    """
    return build_processed_dataset(force_rebuild=False)


if __name__ == "__main__":
    tr, va, te = build_processed_dataset(force_rebuild=True)
    print("\n=== THỐNG KÊ BỘ DỮ LIỆU ĐÃ XỬ LÝ ===")
    for s_name, s_df in [("Train", tr), ("Validation (Dev)", va), ("Test", te)]:
        dist = s_df["sentiment_label"].value_counts(normalize=True).mul(100).round(2).to_dict()
        print(f"- {s_name:16s}: {len(s_df):5d} câu | Phân bố nhãn (%): {dist}")
    print("\nVí dụ 3 câu đầu tập Train:")
    print(
        tr[["sentence", "text_for_ml", "text_for_mining", "sentiment_label"]]
        .head(3)
        .to_string()
    )
