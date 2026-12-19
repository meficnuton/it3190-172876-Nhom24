"""
Cấu hình trung tâm cho toàn bộ dự án UIT-VSFC.
LƯU Ý CHO THÀNH VIÊN: KHÔNG tự ý thay đổi RANDOM_SEED hoặc kích thước tập dữ liệu.
"""

from pathlib import Path
import os
import random
import numpy as np

# 1. Cố định Seed toàn cục để tái lập kết quả 100%
RANDOM_SEED: int = 42

# 2. Hệ thống đường dẫn tương đối chuẩn (chống lỗi hardcode C:\Users\...)
PROJECT_ROOT: Path = Path(__file__).resolve().parent.parent
DATA_DIR: Path = PROJECT_ROOT / "data"
RAW_DATA_DIR: Path = DATA_DIR / "raw"
EXTERNAL_DATA_DIR: Path = DATA_DIR / "external"
PROCESSED_DATA_DIR: Path = DATA_DIR / "processed"

MODELS_DIR: Path = PROJECT_ROOT / "models"
RESULTS_DIR: Path = PROJECT_ROOT / "results"
FIGURES_DIR: Path = PROJECT_ROOT / "reports" / "figures"

# Đảm bảo các thư mục luôn tồn tại
for _folder in [RAW_DATA_DIR, EXTERNAL_DATA_DIR, PROCESSED_DATA_DIR, MODELS_DIR, RESULTS_DIR, FIGURES_DIR]:
    _folder.mkdir(parents=True, exist_ok=True)

# 3. Ánh xạ nhãn chuẩn của bộ dữ liệu UIT-VSFC
SENTIMENT_ID2LABEL: dict[int, str] = {
    0: "Negative",
    1: "Neutral",
    2: "Positive",
}
SENTIMENT_LABEL2ID: dict[str, int] = {v: k for k, v in SENTIMENT_ID2LABEL.items()}

SENTIMENT_VI_LABELS: dict[int, str] = {
    0: "Tiêu cực",
    1: "Trung lập",
    2: "Tích cực",
}

TOPIC_ID2LABEL: dict[int, str] = {
    0: "Lecturer",
    1: "Curriculum",
    2: "Facility",
    3: "Others",
}
TOPIC_VI_LABELS: dict[int, str] = {
    0: "Giảng viên",
    1: "Chương trình đào tạo",
    2: "Cơ sở vật chất",
    3: "Khác",
}

# 4. Kích thước chuẩn của UIT-VSFC (dùng để kiểm tra chống Data Leakage / cắt bớt dữ liệu)
EXPECTED_SPLIT_SIZES: dict[str, int] = {
    "train": 11426,
    "validation": 1583,
    "test": 3166,
}


def seed_everything(seed: int = RANDOM_SEED) -> None:
    """Cố định seed cho Python và NumPy để tái lập kết quả thực nghiệm."""
    random.seed(seed)
    os.environ["PYTHONHASHSEED"] = str(seed)
    np.random.seed(seed)
