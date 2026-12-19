"""
Pipeline tiền xử lý văn bản tiếng Việt chuẩn cho UIT-VSFC (2 nhánh chuyên biệt).
Xuất đồng thời 2 cột phục vụ đúng bản chất từng nhóm thuật toán trong phạm vi môn Học máy & Khai phá dữ liệu:
  1. `text_for_ml`     : Chuẩn hóa Unicode NFC + giải mã emoticon/emoji/teencode/ký hiệu UIT + tách từ PyVi
                         + chữ thường + bỏ dấu câu nhiễu (GIỮ nguyên từ phủ định cho NB, LR, LinearSVM, RF, XGBoost, MLP).
  2. `text_for_mining` : `text_for_ml` đã lọc hư từ rỗng nghĩa nhưng GIỮ từ phủ định & từ khóa cảm xúc
                         (dùng cho Khai phá Luật kết hợp FP-Growth, K-Means/LSA/t-SNE và WordCloud).
"""

from __future__ import annotations

from functools import lru_cache
import json
import re
from types import MappingProxyType
from typing import Iterable, Mapping
import unicodedata

import pandas as pd

from src.config import EXTERNAL_DATA_DIR

# Loại bỏ ký tự ẩn zero-width / BOM / control hay gặp khi copy từ Excel, Google Forms, Web
_ZERO_WIDTH_OR_CTRL = re.compile(
    r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f\u200b-\u200d\u2060\ufeff\ufe0e\ufe0f]"
)

# Regex nhận diện toàn bộ biến thể mã ẩn danh tên riêng trong UIT-VSFC (wzjwz1, wzjwz208, wwzjwz305...)
_WZJWZ_PATTERN = re.compile(r"\bw*wzjwz\d*\b", flags=re.IGNORECASE)

# Giải mã các ký hiệu UIT-VSFC bị dính liền vào giờ, điểm số, phân số, mã lớp và tên miền web
_INLINE_DOUBLEDOT_NUM = re.compile(r"(?<=\d)doubledot(?=\d)", flags=re.IGNORECASE)
_INLINE_FRACTION_NUM = re.compile(r"(?<=\d)fraction(?=\d)", flags=re.IGNORECASE)
_INLINE_DOT_NUM = re.compile(r"(?<=\d)dot(?=\d|[a-z]\d)", flags=re.IGNORECASE)
_INLINE_URL_DOT = re.compile(
    r"\b(?:[a-z0-9]+dot)+(?:com|vn|edu|org|gov|net|io)\b", flags=re.IGNORECASE
)
_DOT_CI = re.compile(r"dot", flags=re.IGNORECASE)

# Ánh xạ các emoji Unicode phổ biến khi người dùng nhập tự do trên CLI / Web Demo về cụm từ chuẩn UIT-VSFC
_UNICODE_EMOJI_MAP: dict[str, str] = {
    "😊": "biểu tượng mỉm cười",
    "🙂": "biểu tượng mỉm cười",
    "☺": "biểu tượng mỉm cười",
    "😀": "biểu tượng vui",
    "😃": "biểu tượng vui",
    "😄": "biểu tượng vui",
    "😁": "biểu tượng vui",
    "😆": "biểu tượng rất vui",
    "😂": "biểu tượng rất vui",
    "🤣": "biểu tượng rất vui",
    "😍": "biểu tượng yêu thích",
    "🥰": "biểu tượng yêu thích",
    "😘": "biểu tượng yêu thích",
    "❤": "biểu tượng yêu thích",
    "💕": "biểu tượng yêu thích",
    "💖": "biểu tượng yêu thích",
    "👍": "biểu tượng thích",
    "👏": "biểu tượng thích",
    "😢": "biểu tượng buồn",
    "😥": "biểu tượng buồn",
    "😞": "biểu tượng buồn",
    "😔": "biểu tượng buồn",
    "☹": "biểu tượng buồn",
    "🙁": "biểu tượng buồn",
    "😭": "biểu tượng rất buồn",
    "😡": "biểu tượng bức xúc",
    "😠": "biểu tượng bức xúc",
    "🤬": "biểu tượng bức xúc",
    "👎": "biểu tượng thất vọng",
    "😮": "biểu tượng ngạc nhiên",
    "😲": "biểu tượng ngạc nhiên",
    "😱": "biểu tượng ngạc nhiên",
}
_UNICODE_EMOJI_PATTERN = re.compile(
    r"(" + "|".join(map(re.escape, _UNICODE_EMOJI_MAP)) + r")\1*"
)

# Tách dấu câu bám ở đầu/cuối token (vd: "colonsad!", "(ko,", "v.v.", ":(!" )
_TRAILING_SENT_PUNCT = re.compile(r"^(.+?)([.!?,]+)$")
_TOKEN_EDGE_PUNCT = re.compile(
    r"^((?:[^\w]|_)*)([^\W_]+(?:[._][^\W_]+)*)((?:[^\w]|_)*)$", flags=re.UNICODE
)
# Ký tự chữ cái hoặc chữ số thực sự (không tính dấu gạch dưới `_`)
_HAS_WORD_CHAR = re.compile(r"[^\W_]", flags=re.UNICODE)

# Giữ chữ cái tiếng Việt, chữ số và dấu `_` nối từ ghép; loại bỏ dấu `_` rời rạc/trang trí ("___", "_hay_")
_NON_WORD_ML_PATTERN = re.compile(r"[^\w\s_]", flags=re.UNICODE)
_STRAY_UNDERSCORE_PATTERN = re.compile(r"_{2,}|(?<![^\W_])_|_(?![^\W_])", flags=re.UNICODE)
_MULTI_SPACE_PATTERN = re.compile(r"\s+")


@lru_cache(maxsize=1)
def _load_dictionaries_cached() -> tuple[Mapping[str, str], Mapping[str, str], frozenset[str]]:
    """Bộ nhớ đệm bất biến nội bộ tránh rò rỉ trạng thái nếu bên ngoài sửa dict/set trả về."""
    emo_path = EXTERNAL_DATA_DIR / "uit_emoticons.json"
    teen_path = EXTERNAL_DATA_DIR / "teencode.json"
    stop_path = EXTERNAL_DATA_DIR / "stopwords_keep_negation.txt"

    emoticons = (
        {
            unicodedata.normalize("NFC", k.strip().lower()): unicodedata.normalize("NFC", v.strip())
            for k, v in json.loads(emo_path.read_text(encoding="utf-8")).items()
        }
        if emo_path.exists()
        else {}
    )
    teencode = (
        {
            unicodedata.normalize("NFC", k.strip().lower()): unicodedata.normalize("NFC", v.strip())
            for k, v in json.loads(teen_path.read_text(encoding="utf-8")).items()
        }
        if teen_path.exists()
        else {}
    )

    stopwords: set[str] = set()
    if stop_path.exists():
        for line in stop_path.read_text(encoding="utf-8").splitlines():
            line = unicodedata.normalize("NFC", line.strip())
            if line and not line.startswith("#"):
                stopwords.add(line.lower())

    return MappingProxyType(emoticons), MappingProxyType(teencode), frozenset(stopwords)


def load_dictionaries() -> tuple[dict[str, str], dict[str, str], set[str]]:
    """Đọc từ điển emoticon UIT, teencode và danh sách stopwords giữ từ phủ định (trả bản sao an toàn)."""
    emoticons, teencode, stopwords = _load_dictionaries_cached()
    return dict(emoticons), dict(teencode), set(stopwords)


load_dictionaries.cache_clear = _load_dictionaries_cached.cache_clear  # type: ignore[attr-defined]


def _word_segment(text: str) -> str:
    """Tách từ tiếng Việt bằng PyVi (nối từ ghép bằng dấu gạch dưới `_`)."""
    if not text:
        return ""
    try:
        from pyvi import ViTokenizer

        return ViTokenizer.tokenize(text)
    except ImportError as exc:
        raise ImportError(
            "Chưa cài đặt thư viện tách từ `pyvi`. Hãy chạy: pip install pyvi"
        ) from exc


def _normalize_single_token(
    tok: str,
    emoticons: Mapping[str, str],
    teencode: Mapping[str, str],
    apply_teencode: bool,
) -> str:
    """Giải mã emoticon/teencode cho từng token, hỗ trợ cả trường hợp dấu câu bám sát rìa token."""
    lower_tok = tok.lower()
    if lower_tok in emoticons:
        return emoticons[lower_tok]
    if apply_teencode and lower_tok in teencode:
        # Từ viết tắt 1 ký tự (như 'k') chỉ mở rộng khi viết thường để không làm hỏng 'lớp K', 'ngôn ngữ R'
        if len(lower_tok) > 1 or tok.islower():
            return teencode[lower_tok]

    sent_punct_match = _TRAILING_SENT_PUNCT.match(tok)
    if sent_punct_match:
        sym_core, sym_trail = sent_punct_match.groups()
        lower_sym = sym_core.lower()
        if lower_sym in emoticons:
            return f"{emoticons[lower_sym]} {sym_trail}"

    match = _TOKEN_EDGE_PUNCT.match(tok)
    if match:
        lead, core, trail = match.groups()
        lower_core = core.lower()
        if lower_core in emoticons:
            return " ".join(p for p in (lead, emoticons[lower_core], trail) if p)
        if apply_teencode and lower_core in teencode:
            # Tránh biến tham số toán/tin học '(k)' hoặc chữ hoa 'K.' thành 'không'
            if len(lower_core) > 1 or (not lead and core.islower()):
                return " ".join(p for p in (lead, teencode[lower_core], trail) if p)

    return tok


def _clean_ml_from_segmented(segmented: str) -> str:
    """Chuẩn hóa chuỗi đã tách từ sang nhánh ML (chữ thường, bỏ dấu câu & gạch dưới rời rạc)."""
    if not segmented:
        return ""
    cleaned = _NON_WORD_ML_PATTERN.sub(" ", segmented.lower())
    cleaned = _STRAY_UNDERSCORE_PATTERN.sub(" ", cleaned)
    return _MULTI_SPACE_PATTERN.sub(" ", cleaned).strip()


def _filter_mining_tokens(clean_ml: str, stopwords: frozenset[str] | set[str]) -> str:
    """
    Lọc stopwords, chữ số thuần túy và ký tự ASCII đơn lẻ nhiễu cho nhánh Data Mining,
    nhưng giữ lại từ tiếng Việt 1 âm tiết có dấu (vd: `ạ`, `ý`, `ổ`) và fallback an toàn về `clean_ml`
    nếu toàn bộ câu chỉ gồm stopwords để không bao giờ sinh chuỗi rỗng `""`.
    """
    if not clean_ml:
        return ""
    tokens = [
        t
        for t in clean_ml.split()
        if t not in stopwords and not t.isdigit() and not (len(t) == 1 and t.isascii())
    ]
    return " ".join(tokens) if tokens else clean_ml


def normalize_base_text(
    text: str,
    replace_anonymized_token: str = "",
    apply_teencode: bool = True,
) -> str:
    """
    Bước làm sạch nền tảng dùng chung cho cả 2 nhánh Học máy & Khai phá dữ liệu:
    - Loại bỏ ký tự ẩn zero-width / BOM và chuẩn hóa bảng mã Unicode dựng sẵn (NFC).
    - Xử lý mã ẩn danh `wzjwz...` / `wwzjwz...` của UIT-VSFC (không gây lặp danh từ `thầy giảng_viên`).
    - Khôi phục ký hiệu giờ (`11doubledot55`), số thập phân (`9dot5`), mã lớp (`it003dote21`), tên miền (`...dotvn`).
    - Giải mã emoji Unicode, emoticon (`colonsmile`, `=)`, `(y)`, `t_t`...) và từ viết tắt an toàn.
    """
    if not isinstance(text, str):
        return ""

    text = _ZERO_WIDTH_OR_CTRL.sub("", text)
    if not text.strip():
        return ""

    # 1. Chuẩn hóa Unicode NFC (tránh lệch mã tổ hợp vs dựng sẵn)
    text = unicodedata.normalize("NFC", text.strip())

    # 2. Xử lý mã ẩn danh tên riêng trong UIT-VSFC (fallback về 'ẩn danh' nếu câu chỉ chứa mã wzjwz)
    had_wzjwz = bool(_WZJWZ_PATTERN.search(text))
    text = _WZJWZ_PATTERN.sub(replace_anonymized_token, text)
    if had_wzjwz and not _HAS_WORD_CHAR.search(text):
        text = "ẩn danh"

    # 3. Giải mã emoji Unicode (kể cả khi viết dính liền chữ như "nóng quá😢" hoặc lặp "😭😭😭")
    text = _UNICODE_EMOJI_PATTERN.sub(lambda m: f" {_UNICODE_EMOJI_MAP[m.group(1)]} ", text)

    # 4. Giải mã các ký hiệu UIT-VSFC nhúng bên trong chữ số / phân số / mã lớp / tên miền
    text = _INLINE_DOUBLEDOT_NUM.sub(":", text)
    text = _INLINE_FRACTION_NUM.sub("/", text)
    text = _INLINE_DOT_NUM.sub(".", text)
    text = _INLINE_URL_DOT.sub(lambda m: _DOT_CI.sub(".", m.group(0)), text)

    emoticons, teencode, _ = _load_dictionaries_cached()

    # 5. Giải mã token emoticon đặc thù của UIT-VSFC & từ viết tắt sinh viên
    normalized_tokens = [
        _normalize_single_token(tok, emoticons, teencode, apply_teencode=apply_teencode)
        for tok in text.split()
    ]

    text = " ".join(normalized_tokens)
    return _MULTI_SPACE_PATTERN.sub(" ", text).strip()


def preprocess_for_ml(text: str, remove_stopwords: bool = False) -> str:
    """
    Chuẩn bị đầu vào cho Học máy cổ điển (TF-IDF, Word2Vec), Mạng Nơ-ron cơ bản (MLP/ANN) và Khai phá dữ liệu.
    """
    base = normalize_base_text(text, replace_anonymized_token="", apply_teencode=True)
    if not base:
        return ""
    cleaned = _clean_ml_from_segmented(_word_segment(base))

    if remove_stopwords:
        _, _, stopwords = _load_dictionaries_cached()
        return _filter_mining_tokens(cleaned, stopwords)

    return cleaned


def preprocess_dataframe(df: pd.DataFrame, text_col: str = "sentence") -> pd.DataFrame:
    """
    Áp dụng toàn bộ pipeline lên DataFrame UIT-VSFC và sinh ra 2 cột chuẩn hóa nhất quán 100%:
    `text_for_ml` và `text_for_mining`. Tách từ 1 lần duy nhất cho mỗi câu để đạt tốc độ tối ưu.
    """
    if text_col not in df.columns:
        raise KeyError(
            f"Không tìm thấy cột `{text_col}` trong DataFrame (các cột hiện có: {list(df.columns)})"
        )

    out = df.copy()
    sentences: Iterable[str] = out[text_col].fillna("").astype(str).tolist()

    ml_texts: list[str] = []
    mining_texts: list[str] = []
    _, _, stopwords = _load_dictionaries_cached()

    for raw_sent in sentences:
        base = normalize_base_text(raw_sent, replace_anonymized_token="", apply_teencode=True)
        seg_txt = _MULTI_SPACE_PATTERN.sub(" ", _word_segment(base)).strip() if base else ""

        # Nhánh 1: ML & Basic MLP (chữ thường, loại dấu câu nhiễu; đồng bộ 100% với `preprocess_for_ml`)
        clean_ml = _clean_ml_from_segmented(seg_txt)
        ml_texts.append(clean_ml)

        # Nhánh 2: Data Mining (đồng bộ 100% với `preprocess_for_ml(..., remove_stopwords=True)`)
        mining_texts.append(_filter_mining_tokens(clean_ml, stopwords))

    out["text_for_ml"] = ml_texts
    out["text_for_mining"] = mining_texts
    return out
