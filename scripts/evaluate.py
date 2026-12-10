"""
evaluate.py — Tổng hợp và so sánh 3 lớp detector D05 (mục D).

Đọc 3 file dự đoán đã có sẵn từ các bước trước:
  - rule_predictions.csv   (detector_rule.py)  -> cột rule_flag,  TOÀN BỘ dataset
  - chain_predictions.csv  (correlate.py)      -> cột chain_flag, TOÀN BỘ dataset
  - ml_predictions.csv     (train.py)          -> cột ml_pred,    CHỈ tập test
                                                   (các scenario ML CHƯA từng
                                                   thấy lúc train — xem train.py)

Vì ML chỉ có dự đoán công bằng (chưa rò rỉ) trên một tập con, phần "Ensemble
kết hợp 3 lớp" CHỈ được tính trên đúng tập con đó, để so sánh công bằng giữa
3 lớp trên cùng một nhóm scenario. Rule và Chain (không cần train) được báo
cáo riêng thêm trên TOÀN BỘ dataset vì bản chất chúng không có khái niệm
train/test.

Cách chạy (ở cùng thư mục chứa 3 file CSV kết quả):
    python evaluate.py --rule-predictions rule_predictions.csv \
        --chain-predictions chain_predictions.csv \
        --ml-predictions ml_predictions.csv \
        --out comparison_report.csv
"""
import argparse
import time

import pandas as pd


def compute_metrics(y_true, y_pred) -> dict:
    tp = int(((y_true == 1) & (y_pred == 1)).sum())
    fp = int(((y_true == 0) & (y_pred == 1)).sum())
    fn = int(((y_true == 1) & (y_pred == 0)).sum())
    tn = int(((y_true == 0) & (y_pred == 0)).sum())
    precision = tp / (tp + fp) if (tp + fp) else 0.0
    recall = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * precision * recall / (precision + recall) if (precision + recall) else 0.0
    fpr = fp / (fp + tn) if (fp + tn) else 0.0
    return dict(tp=tp, fp=fp, fn=fn, tn=tn, precision=precision, recall=recall, f1=f1, fpr=fpr)


def print_metrics(name: str, m: dict):
    print(f"\n-- {name} --")
    print(f"TP={m['tp']}  FP={m['fp']}  FN={m['fn']}  TN={m['tn']}")
    print(f"Precision={m['precision']:.3f}  Recall={m['recall']:.3f}  F1={m['f1']:.3f}  FPR={m['fpr']:.3f}")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--rule-predictions", required=True)
    ap.add_argument("--chain-predictions", required=True)
    ap.add_argument("--ml-predictions", required=True)
    ap.add_argument("--out", default="comparison_report.csv")
    args = ap.parse_args()

    rule_df = pd.read_csv(args.rule_predictions)
    chain_df = pd.read_csv(args.chain_predictions)
    ml_df = pd.read_csv(args.ml_predictions)

    for name, d in [("rule", rule_df), ("chain", chain_df), ("ml", ml_df)]:
        if "ProcessGuid" not in d.columns:
            raise SystemExit(f"File {name}-predictions thiếu cột ProcessGuid, không thể ghép nối.")

    # ===== Phần 1: từng lớp trên TOÀN BỘ dataset (Rule, Chain không cần train) =====
    print("=" * 70)
    print("PHẦN 1 — Từng lớp trên TOÀN BỘ dataset")
    print("=" * 70)

    y_rule_true = (rule_df["label"] != "benign").astype(int)
    t0 = time.perf_counter()
    _ = rule_df["rule_flag"]  # đã tính sẵn; đo lại thời gian đọc cột tượng trưng
    t_rule = time.perf_counter() - t0
    m_rule_full = compute_metrics(y_rule_true, rule_df["rule_flag"].astype(int))
    print_metrics(f"Lớp 1 (Rule) — toàn bộ {len(rule_df)} dòng", m_rule_full)

    y_chain_true = (chain_df["label"] != "benign").astype(int)
    m_chain_full = compute_metrics(y_chain_true, chain_df["chain_flag"].astype(int))
    print_metrics(f"Lớp 3 (Chain) — toàn bộ {len(chain_df)} dòng", m_chain_full)

    y_ml_true = (ml_df["label"] != "benign").astype(int)
    m_ml_test = compute_metrics(y_ml_true, ml_df["ml_pred"].astype(int))
    print_metrics(
        f"Lớp 2 (ML) — CHỈ {len(ml_df)} dòng thuộc scenario chưa thấy lúc train "
        f"({sorted(ml_df['scenario_id'].unique())})",
        m_ml_test,
    )
    print(
        "\n(Lưu ý: Lớp 2 không có số liệu trên TOÀN BỘ dataset vì phần còn lại "
        "đã dùng để train — áp model lên dữ liệu đã train sẽ cho số liệu ảo, "
        "không phản ánh đúng khả năng tổng quát hoá.)"
    )

    # ===== Phần 2: Ensemble công bằng — CHỈ trên tập ML-test =====
    print("\n" + "=" * 70)
    print("PHẦN 2 — Ensemble 3 lớp, CHỈ trên scenario ML chưa từng thấy (so sánh công bằng)")
    print("=" * 70)

    fair_guids = set(ml_df["ProcessGuid"])
    print(f"Số event trong tập so sánh công bằng: {len(fair_guids)}")

    base = ml_df[["ProcessGuid", "scenario_id", "label", "CommandLine"]].copy()
    base = base.merge(
        rule_df[["ProcessGuid", "rule_flag"]], on="ProcessGuid", how="left"
    ).merge(
        chain_df[["ProcessGuid", "chain_flag"]], on="ProcessGuid", how="left"
    ).merge(
        ml_df[["ProcessGuid", "ml_pred"]], on="ProcessGuid", how="left"
    )

    missing = base[base[["rule_flag", "chain_flag", "ml_pred"]].isna().any(axis=1)]
    if len(missing):
        print(
            f"CẢNH BÁO: {len(missing)} dòng không ghép đủ cả 3 lớp (thiếu rule/chain "
            "cho ProcessGuid đó) -> loại khỏi phần so sánh ensemble."
        )
        base = base.dropna(subset=["rule_flag", "chain_flag", "ml_pred"])

    base["rule_flag"] = base["rule_flag"].astype(int)
    base["chain_flag"] = base["chain_flag"].astype(int)
    base["ml_pred"] = base["ml_pred"].astype(int)
    base["vote_sum"] = base["rule_flag"] + base["chain_flag"] + base["ml_pred"]

    base["ensemble_or"] = (base["vote_sum"] >= 1).astype(int)
    base["ensemble_majority"] = (base["vote_sum"] >= 2).astype(int)

    y_true = (base["label"] != "benign").astype(int)
    for col, name in [
        ("rule_flag", "Lớp 1 (Rule) — trên tập công bằng"),
        ("chain_flag", "Lớp 3 (Chain) — trên tập công bằng"),
        ("ml_pred", "Lớp 2 (ML) — trên tập công bằng"),
        ("ensemble_or", "Ensemble OR (≥1/3 lớp báo)"),
        ("ensemble_majority", "Ensemble đa số (≥2/3 lớp báo)"),
    ]:
        m = compute_metrics(y_true, base[col])
        print_metrics(name, m)

    print("\n== Theo từng scenario_id (tập công bằng, Ensemble đa số) ==")
    summary = (
        base.groupby(["scenario_id", "label"])["ensemble_majority"]
        .agg(["sum", "count"])
        .rename(columns={"sum": "flagged", "count": "total"})
    )
    summary["flag_rate"] = (summary["flagged"] / summary["total"]).round(3)
    print(summary)

    print("\n== False Positives / False Negatives của Ensemble đa số (nếu có) ==")
    fp_rows = base[(y_true == 0) & (base["ensemble_majority"] == 1)]
    fn_rows = base[(y_true == 1) & (base["ensemble_majority"] == 0)]
    print("FP:", "(không có)" if not len(fp_rows) else "\n" + fp_rows[["scenario_id", "CommandLine"]].to_string(index=False))
    print("FN:", "(không có)" if not len(fn_rows) else "\n" + fn_rows[["scenario_id", "CommandLine"]].to_string(index=False))

    base.to_csv(args.out, index=False)
    print(f"\nĐã ghi {args.out}")

    print(
        f"\n(Thời gian đọc/tra cột rule_flag có sẵn: {t_rule*1000:.2f} ms — đây KHÔNG phải "
        "latency thật của việc tính rule từ đầu, chỉ mang tính tham khảo. Latency thật của "
        "từng lớp nên đo trực tiếp khi chạy detector_rule.py / train.py / correlate.py, vì "
        "mỗi lớp có chi phí tính khác nhau: rule gần như tức thời trên từng dòng, ML cần "
        "suy luận qua cây quyết định, còn chain cần dựng chỉ mục trên TOÀN BỘ log trước khi "
        "tra cứu — chi phí chủ yếu nằm ở bước dựng chỉ mục một lần, không phải mỗi sự kiện.)"
    )


if __name__ == "__main__":
    main()