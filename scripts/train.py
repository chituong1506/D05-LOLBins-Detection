"""
train.py — Lớp 2 (ML) của detector D05.
Train RandomForest trên dataset.csv, CHIA TRAIN/TEST THEO scenario_id
(không random theo từng dòng) để tránh rò rỉ dữ liệu: các dòng của cùng
một scenario gần như giống hệt nhau (chạy lại cùng 1 lệnh nhiều lần),
nên nếu chia random theo dòng, train và test sẽ "nhìn thấy" cùng kịch bản
và độ chính xác sẽ bị thổi phồng giả tạo.

Cách chia: với mỗi nhãn (benign / malicious_sim), chọn ngẫu nhiên (có seed
cố định) một phần scenario_id làm test, phần còn lại làm train. Điều này
đồng thời mô phỏng tình huống thực tế: liệu model có phát hiện được một
BIẾN THỂ CHƯA TỪNG THẤY khi train hay không — một phép thử mạnh hơn nhiều
so với cross-validation ngẫu nhiên thông thường.

Cách chạy:
    python train.py --dataset dataset.csv --test-frac 0.3 --seed 42 \
        --model-out model.joblib --out ml_predictions.csv
"""
import argparse
import random

import joblib
import pandas as pd
from sklearn.ensemble import RandomForestClassifier

NUMERIC_BOOL_COLS = [
    "is_renamed",
    "path_is_system32",
    "path_is_programfiles",
    "path_is_userwritable",
    "cmdline_has_url",
    "cmdline_has_urlcache",
    "cmdline_has_decode",
    "cmdline_has_encode",
    "cmdline_has_hashfile",
    "cmdline_has_store",
    "cmdline_target_in_userwritable",
    "parent_is_standard",
    "current_dir_is_lab_or_user",
]
NUMERIC_COLS = ["cmdline_length", "parent_cmdline_length"]
CATEGORICAL_COLS = ["original_filename", "parent_name", "integrity_level"]

# Các cột KHÔNG được đưa vào làm feature vì sẽ gây rò rỉ nhãn hoặc không
# tổng quát hóa được (định danh, text thô đã được trích đặc trưng riêng).
LEAK_OR_ID_COLS = [
    "Time", "ProcessGuid", "ParentProcessGuid", "Image", "CommandLine",
    "batch", "run_id", "scenario_id", "label", "user",
]


def group_split(df: pd.DataFrame, test_frac: float, seed: int):
    """Chia theo scenario_id, cân bằng theo nhãn, trả về (train_idx, test_idx, test_groups)."""
    rng = random.Random(seed)
    test_groups = []
    for label, grp in df.groupby("label")["scenario_id"].unique().items():
        groups = sorted(grp.tolist())
        n_test = max(1, round(len(groups) * test_frac))
        chosen = rng.sample(groups, n_test)
        test_groups.extend(chosen)
        print(f"  Nhãn '{label}': {len(groups)} scenario -> test: {chosen}")

    is_test = df["scenario_id"].isin(test_groups)
    return df[~is_test].index, df[is_test].index, test_groups


def build_feature_matrix(df: pd.DataFrame, train_columns=None):
    """Mã hoá đặc trưng. Nếu train_columns được truyền vào (lúc transform tập
    test), reindex để đảm bảo đúng thứ tự cột như lúc train (one-hot có thể
    thiếu category ở tập test nhỏ)."""
    num = df[NUMERIC_BOOL_COLS + NUMERIC_COLS].copy()
    for c in NUMERIC_BOOL_COLS:
        num[c] = num[c].astype(int)

    cat = pd.get_dummies(df[CATEGORICAL_COLS].astype(str), prefix=CATEGORICAL_COLS)
    X = pd.concat([num, cat], axis=1)

    if train_columns is not None:
        X = X.reindex(columns=train_columns, fill_value=0)
    return X


def compute_metrics(y_true, y_pred):
    tp = int(((y_true == 1) & (y_pred == 1)).sum())
    fp = int(((y_true == 0) & (y_pred == 1)).sum())
    fn = int(((y_true == 1) & (y_pred == 0)).sum())
    tn = int(((y_true == 0) & (y_pred == 0)).sum())
    precision = tp / (tp + fp) if (tp + fp) else 0.0
    recall = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * precision * recall / (precision + recall) if (precision + recall) else 0.0
    fpr = fp / (fp + tn) if (fp + tn) else 0.0
    return dict(tp=tp, fp=fp, fn=fn, tn=tn, precision=precision, recall=recall, f1=f1, fpr=fpr)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dataset", required=True)
    ap.add_argument("--test-frac", type=float, default=0.3)
    ap.add_argument("--seed", type=int, default=42)
    ap.add_argument("--n-estimators", type=int, default=200)
    ap.add_argument("--model-out", default="model.joblib")
    ap.add_argument("--out", default="ml_predictions.csv")
    args = ap.parse_args()

    df = pd.read_csv(args.dataset)
    df["y"] = (df["label"] != "benign").astype(int)

    print("== Chia train/test theo scenario_id ==")
    train_idx, test_idx, test_groups = group_split(df, args.test_frac, args.seed)
    train_df, test_df = df.loc[train_idx], df.loc[test_idx]
    print(f"Train: {len(train_df)} dòng ({train_df['scenario_id'].nunique()} scenario)")
    print(f"Test:  {len(test_df)} dòng ({test_df['scenario_id'].nunique()} scenario) -> {sorted(test_groups)}")

    X_train = build_feature_matrix(train_df)
    X_test = build_feature_matrix(test_df, train_columns=X_train.columns)
    y_train, y_test = train_df["y"].values, test_df["y"].values

    clf = RandomForestClassifier(
        n_estimators=args.n_estimators,
        class_weight="balanced",
        random_state=args.seed,
        max_depth=None,
    )
    clf.fit(X_train, y_train)

    y_pred = clf.predict(X_test)
    metrics = compute_metrics(y_test, y_pred)

    print("\n== Kết quả Lớp 2 (ML - RandomForest) trên tập test (scenario chưa thấy lúc train) ==")
    print(f"TP={metrics['tp']}  FP={metrics['fp']}  FN={metrics['fn']}  TN={metrics['tn']}")
    print(
        f"Precision={metrics['precision']:.3f}  Recall={metrics['recall']:.3f}  "
        f"F1={metrics['f1']:.3f}  FPR={metrics['fpr']:.3f}"
    )

    print("\n== Feature importance (top 15) ==")
    importances = pd.Series(clf.feature_importances_, index=X_train.columns).sort_values(ascending=False)
    print(importances.head(15).to_string())

    test_df = test_df.copy()
    test_df["ml_pred"] = y_pred
    test_df["ml_proba"] = clf.predict_proba(X_test)[:, 1]

    print("\n== Theo từng scenario_id trong tập test ==")
    summary = (
        test_df.groupby(["scenario_id", "label"])["ml_pred"]
        .agg(["sum", "count"])
        .rename(columns={"sum": "flagged", "count": "total"})
    )
    summary["flag_rate"] = (summary["flagged"] / summary["total"]).round(3)
    print(summary)

    fp_rows = test_df[(test_df["y"] == 0) & (test_df["ml_pred"] == 1)]
    print("\n== False Positives trên tập test ==")
    print(fp_rows[["scenario_id", "CommandLine"]].to_string(index=False) if len(fp_rows) else "(không có)")

    fn_rows = test_df[(test_df["y"] == 1) & (test_df["ml_pred"] == 0)]
    print("\n== False Negatives trên tập test ==")
    print(fn_rows[["scenario_id", "CommandLine"]].to_string(index=False) if len(fn_rows) else "(không có)")

    joblib.dump({"model": clf, "columns": list(X_train.columns)}, args.model_out)
    test_df.to_csv(args.out, index=False)
    print(f"\nĐã lưu model: {args.model_out}")
    print(f"Đã lưu dự đoán tập test: {args.out}")


if __name__ == "__main__":
    main()