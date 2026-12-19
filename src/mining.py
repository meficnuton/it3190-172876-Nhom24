"""
Tiện ích khai phá luật kết hợp cho dữ liệu phản hồi sinh viên (UIT-VSFC).
Sử dụng thư viện chuẩn `mlxtend` (TransactionEncoder, fpgrowth, association_rules).
"""

from __future__ import annotations

from collections import Counter
import pandas as pd
from mlxtend.frequent_patterns import association_rules, fpgrowth
from mlxtend.preprocessing import TransactionEncoder

from src.config import SENTIMENT_ID2LABEL, SENTIMENT_LABEL2ID, TOPIC_ID2LABEL

RULE_COLUMNS: list[str] = [
    "antecedents_str",
    "target_sentiment",
    "support_count",
    "support",
    "confidence",
    "lift",
    "conviction",
    "kulczynski",
    "imbalance_ratio",
]


def _extra_rule_metrics(
    sup_a_cnt: int,
    sup_b_cnt: int,
    sup_ab_cnt: int,
    n_tx: int,
) -> tuple[float, float, float]:
    """
    Tính 3 độ đo chuẩn giáo trình Han–Kamber–Pei (Ch. 6) cho luật kết hợp A => B:
    - Conviction (Brin et al., 1997): (1 - P(B)) / (1 - P(B|A)) (inf nếu Conf = 1)
    - Kulczynski (1927, bất biến Null): 0.5 * (P(B|A) + P(A|B))
    - Imbalance Ratio (Wu–Chen–Han, 2010): |c(A) - c(B)| / (c(A) + c(B) - c(A u B))
    """
    conf_ab = sup_ab_cnt / float(sup_a_cnt) if sup_a_cnt > 0 else 0.0
    conf_ba = sup_ab_cnt / float(sup_b_cnt) if sup_b_cnt > 0 else 0.0
    p_b = sup_b_cnt / float(n_tx) if n_tx > 0 else 0.0
    conviction = float("inf") if conf_ab >= 1.0 - 1e-12 else round((1.0 - p_b) / (1.0 - conf_ab), 4)
    kulczynski = round(0.5 * (conf_ab + conf_ba), 4)
    denom_ir = sup_a_cnt + sup_b_cnt - sup_ab_cnt
    imbalance_ratio = round(abs(sup_a_cnt - sup_b_cnt) / float(denom_ir), 4) if denom_ir > 0 else 0.0
    return conviction, kulczynski, imbalance_ratio


def build_sentiment_transactions(
    df: pd.DataFrame,
    text_col: str = "text_for_mining",
    include_topic: bool = True,
    max_vocab: int = 150,
) -> list[list[str]]:
    """
    Chuyển mỗi dòng phản hồi thành một giỏ giao dịch gồm:
    - Các từ khóa phổ biến nhất (`WORD=...`, lọc theo `max_vocab`)
    - Nhãn chủ đề (`TOPIC=...`, nếu `include_topic=True`)
    - Nhãn cảm xúc (`SENTIMENT=...`)
    """
    if df.empty:
        return []

    word_lists = df[text_col].fillna("").astype(str).str.split().tolist()
    counts = Counter(tok for words in word_lists for tok in words if tok)
    top_words = {
        word
        for word, _ in sorted(counts.items(), key=lambda kv: (-kv[1], kv[0]))[:max_vocab]
    }

    transactions: list[list[str]] = []
    topics = df["topic"].tolist() if include_topic else [None] * len(df)
    for words, topic_id, sent_id in zip(word_lists, topics, df["sentiment"].tolist()):
        items = sorted({f"WORD={w}" for w in words if w in top_words})
        if include_topic and topic_id is not None:
            items.append(f"TOPIC={TOPIC_ID2LABEL[int(topic_id)]}")
        items.append(f"SENTIMENT={SENTIMENT_ID2LABEL[int(sent_id)]}")
        transactions.append(items)
    return transactions


def _mine_target_sentiment_fast(
    df_encoded: pd.DataFrame,
    target_sentiment: str,
    min_support: float,
    min_confidence: float,
    min_lift: float,
    max_len: int,
    require_word_item: bool,
) -> pd.DataFrame:
    """
    Tối ưu khai phá luật cho 1 nhãn đích bằng `mlxtend.fpgrowth`:
    Chỉ chạy `fpgrowth` trên tập con giao dịch mang nhãn đích để tìm tập tiền đề A
    thỏa `min_support` toàn cục, rồi đối chiếu mẫu số `count(A)` trên toàn bộ tập.
    Kết quả khớp 100% về mặt toán học nhưng nhanh hơn hàng trăm lần với lớp hiếm.
    """
    target_col = f"SENTIMENT={target_sentiment}"
    if target_col not in df_encoded.columns:
        return pd.DataFrame(columns=RULE_COLUMNS)

    n_tx = len(df_encoded)
    mask_target = df_encoded[target_col].to_numpy()
    n_target = int(mask_target.sum())
    if n_target == 0:
        return pd.DataFrame(columns=RULE_COLUMNS)

    min_count_global = max(1, int(round(min_support * n_tx)))
    if min_count_global > n_target:
        return pd.DataFrame(columns=RULE_COLUMNS)

    sub_cols = [c for c in df_encoded.columns if not c.startswith("SENTIMENT=")]
    df_sub = df_encoded.loc[mask_target, sub_cols]
    local_min_support = max(min_count_global / float(n_target), 1e-6)

    freq_sub = fpgrowth(
        df_sub,
        min_support=local_min_support,
        use_colnames=True,
        max_len=max(1, max_len - 1),
    )
    if freq_sub.empty:
        return pd.DataFrame(columns=RULE_COLUMNS)

    supp_c = n_target / float(n_tx)
    arr_all = df_encoded[sub_cols]
    rows: list[dict[str, object]] = []
    for _, r in freq_sub.iterrows():
        antecedents = list(r["itemsets"])
        if require_word_item and not any(it.startswith("WORD=") for it in antecedents):
            continue
        sup_ac_cnt = int(round(float(r["support"]) * n_target))
        if sup_ac_cnt < min_count_global:
            continue
        sup_a_cnt = int(arr_all[antecedents].all(axis=1).sum())
        if sup_a_cnt == 0:
            continue
        conf = sup_ac_cnt / float(sup_a_cnt)
        if conf < min_confidence:
            continue
        lift_val = conf / supp_c
        if lift_val < min_lift:
            continue
        conv_val, kulc_val, ir_val = _extra_rule_metrics(
            sup_a_cnt=sup_a_cnt,
            sup_b_cnt=n_target,
            sup_ab_cnt=sup_ac_cnt,
            n_tx=n_tx,
        )
        rows.append(
            {
                "antecedents_str": ", ".join(sorted(antecedents)),
                "target_sentiment": target_sentiment,
                "support_count": sup_ac_cnt,
                "support": round(sup_ac_cnt / float(n_tx), 6),
                "confidence": round(conf, 6),
                "lift": round(lift_val, 4),
                "conviction": conv_val,
                "kulczynski": kulc_val,
                "imbalance_ratio": ir_val,
            }
        )

    if not rows:
        return pd.DataFrame(columns=RULE_COLUMNS)
    return (
        pd.DataFrame(rows, columns=RULE_COLUMNS)
        .sort_values(by=["lift", "confidence", "support"], ascending=[False, False, False])
        .reset_index(drop=True)
    )


def mine_sentiment_rules(
    transactions: list[list[str]],
    min_support: float = 0.008,
    min_confidence: float = 0.65,
    min_lift: float = 1.2,
    max_len: int = 3,
    target_sentiment: str | None = None,
    require_word_item: bool = True,
) -> pd.DataFrame:
    """
    Khai phá tập phổ biến bằng `mlxtend.frequent_patterns.fpgrowth` và trích xuất
    các luật kết hợp dạng `{WORD=..., TOPIC=...} => SENTIMENT=...`.
    """
    if not transactions:
        return pd.DataFrame(columns=RULE_COLUMNS)

    te = TransactionEncoder()
    encoded = te.fit(transactions).transform(transactions)
    df_encoded = pd.DataFrame(encoded, columns=te.columns_)

    if target_sentiment is not None:
        normalized = target_sentiment.strip().removeprefix("SENTIMENT=")
        if normalized not in SENTIMENT_LABEL2ID:
            raise ValueError(f"Nhãn cảm xúc không hợp lệ: {target_sentiment!r}")
        return _mine_target_sentiment_fast(
            df_encoded=df_encoded,
            target_sentiment=normalized,
            min_support=min_support,
            min_confidence=min_confidence,
            min_lift=min_lift,
            max_len=max_len,
            require_word_item=require_word_item,
        )

    freq_itemsets = fpgrowth(
        df_encoded,
        min_support=min_support,
        use_colnames=True,
        max_len=max_len,
    )
    if freq_itemsets.empty:
        return pd.DataFrame(columns=RULE_COLUMNS)

    rules = association_rules(
        freq_itemsets,
        metric="confidence",
        min_threshold=min_confidence,
    )
    if rules.empty:
        return pd.DataFrame(columns=RULE_COLUMNS)

    n_tx = len(transactions)
    rows: list[dict[str, object]] = []
    for _, row in rules.iterrows():
        consequents = row["consequents"]
        antecedents = row["antecedents"]
        if len(consequents) != 1:
            continue
        cons_item = next(iter(consequents))
        if not cons_item.startswith("SENTIMENT="):
            continue
        if any(it.startswith("SENTIMENT=") for it in antecedents):
            continue
        if require_word_item and not any(it.startswith("WORD=") for it in antecedents):
            continue

        lift_val = float(row["lift"])
        if lift_val < min_lift:
            continue

        support_val = float(row["support"])
        sup_ab_cnt = int(round(support_val * n_tx))
        sup_a_cnt = int(round(float(row["antecedent support"]) * n_tx))
        sup_b_cnt = int(round(float(row["consequent support"]) * n_tx))
        conv_val, kulc_val, ir_val = _extra_rule_metrics(
            sup_a_cnt=sup_a_cnt,
            sup_b_cnt=sup_b_cnt,
            sup_ab_cnt=sup_ab_cnt,
            n_tx=n_tx,
        )
        rows.append(
            {
                "antecedents_str": ", ".join(sorted(antecedents)),
                "target_sentiment": cons_item.removeprefix("SENTIMENT="),
                "support_count": sup_ab_cnt,
                "support": round(support_val, 6),
                "confidence": round(float(row["confidence"]), 6),
                "lift": round(lift_val, 4),
                "conviction": conv_val,
                "kulczynski": kulc_val,
                "imbalance_ratio": ir_val,
            }
        )

    if not rows:
        return pd.DataFrame(columns=RULE_COLUMNS)

    return (
        pd.DataFrame(rows, columns=RULE_COLUMNS)
        .sort_values(by=["lift", "confidence", "support"], ascending=[False, False, False])
        .reset_index(drop=True)
    )
