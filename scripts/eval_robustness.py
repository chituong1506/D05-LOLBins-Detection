"""
eval_robustness.py — Đánh giá độ ổn định của Lớp 2 (20 seed & Leave-One-Scenario-Out),
so sánh Ensemble OR vs Đa số trên ML LOSO, và kiểm tra mức độ phụ thuộc đường dẫn
\\markers\\ của Lớp 3.

Cách chạy (trong thư mục scripts):
    $env:PYTHONUTF8="1"
    python eval_robustness.py
"""
from pathlib import Path
import pandas as pd
from sklearn.ensemble import RandomForestClassifier

import correlate as C
import parse_label as P
import train as T

DATA_DIR = Path(__file__).resolve().parent.parent / "D05_data"
DATASET = Path(__file__).resolve().parent / "dataset.csv"
RULE_PRED = Path(__file__).resolve().parent / "rule_predictions.csv"
CHAIN_PRED = Path(__file__).resolve().parent / "chain_predictions.csv"


def main():
    df = pd.read_csv(DATASET)
    df["y"] = (df["label"] != "benign").astype(int)
    rule = pd.read_csv(RULE_PRED)
    chain = pd.read_csv(CHAIN_PRED)

    # 1. Đánh giá 20 seed (0..19)
    f1s = []
    for s in range(20):
        tr_i, te_i, _ = T.group_split(df, 0.3, s)
        Xtr = T.build_feature_matrix(df.loc[tr_i])
        Xte = T.build_feature_matrix(df.loc[te_i], train_columns=Xtr.columns)
        clf = RandomForestClassifier(n_estimators=200, class_weight="balanced", random_state=s).fit(
            Xtr, df.loc[tr_i, "y"]
        )
        m = T.compute_metrics(df.loc[te_i, "y"].values, clf.predict(Xte))
        f1s.append(round(m["f1"], 3))
    print("\n== 1. Lớp 2 (RandomForest) trên 20 seed (0..19) ==")
    print(f"Số seed đạt F1=1.000: {sum(x == 1.0 for x in f1s)}/20 | Min={min(f1s):.3f} | Mean={sum(f1s)/len(f1s):.3f}")

    # 2. Leave-One-Scenario-Out (14 folds) + Ensemble OR vs Đa số
    loso_pred = pd.Series(index=df.index, dtype=int)
    for sid in sorted(df["scenario_id"].unique()):
        tr = df[df["scenario_id"] != sid]
        te = df[df["scenario_id"] == sid]
        Xtr = T.build_feature_matrix(tr)
        Xte = T.build_feature_matrix(te, train_columns=Xtr.columns)
        clf = RandomForestClassifier(n_estimators=200, class_weight="balanced", random_state=42).fit(Xtr, tr["y"])
        loso_pred.loc[te.index] = clf.predict(Xte)

    merged = df[["ProcessGuid", "scenario_id", "label", "y"]].copy()
    merged["ml_loso"] = loso_pred.values
    merged = merged.merge(rule[["ProcessGuid", "rule_flag"]], on="ProcessGuid").merge(
        chain[["ProcessGuid", "chain_flag"]], on="ProcessGuid"
    )
    merged["vote"] = merged["rule_flag"].astype(int) + merged["ml_loso"].astype(int) + merged["chain_flag"].astype(int)

    print("\n== 2. Leave-One-Scenario-Out (14 folds, toàn bộ 664 mẫu) ==")
    for name, pred in [
        ("Lớp 2 (ML - LOSO)", merged["ml_loso"]),
        ("Ensemble OR (≥1/3, dùng ML LOSO)", (merged["vote"] >= 1).astype(int)),
        ("Ensemble Đa số (≥2/3, dùng ML LOSO)", (merged["vote"] >= 2).astype(int)),
    ]:
        m = T.compute_metrics(merged["y"].values, pred.values)
        print(
            f"  {name:36s}: TP={m['tp']} FP={m['fp']} FN={m['fn']} TN={m['tn']} | "
            f"P={m['precision']:.3f} R={m['recall']:.3f} F1={m['f1']:.3f} FPR={m['fpr']:.3f}"
        )

    # 3. Lớp 3 khi bỏ đường dẫn riêng của lab (\markers\)
    all_ev = P.load_all_sysmon(DATA_DIR)
    all_ev["Time"] = pd.to_datetime(all_ev["Time"], utc=True, errors="coerce")
    all_ev = all_ev.dropna(subset=["Time"])
    gt = P.load_ground_truth(DATA_DIR)
    bg = P.load_background_windows(DATA_DIR)
    lab = P.label_events(all_ev, gt, bg)
    lab = lab[lab["label"] != "unlabeled"].copy()
    lab["Time"] = pd.to_datetime(lab["Time"], utc=True)
    ctx = C.build_index(all_ev)
    C.USER_WRITABLE_MARKERS = ("\\users\\", "\\temp\\", "\\public\\", "\\appdata\\")
    flags = [1 if C.chain_score(ev, *ctx, 30)[0] >= 1 else 0 for _, ev in lab.iterrows()]
    m_nm = T.compute_metrics((lab["label"] != "benign").astype(int).values, pd.Series(flags).values)
    print("\n== 3. Lớp 3 (Chain) khi bỏ đường dẫn lab '\\markers\\' ==")
    print(
        f"  TP={m_nm['tp']} FP={m_nm['fp']} FN={m_nm['fn']} TN={m_nm['tn']} | "
        f"P={m_nm['precision']:.3f} R={m_nm['recall']:.3f} F1={m_nm['f1']:.3f} FPR={m_nm['fpr']:.3f}"
    )


if __name__ == "__main__":
    main()
