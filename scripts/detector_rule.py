"""
detector_rule.py — Lớp 1 (Rule-based) của detector D05.
Áp các luật tương đương Sigma lên dataset.csv (do parse_label.py tạo ra),
in ra Precision/Recall/F1/FPR và bảng kết quả theo từng scenario_id
(để dùng cho mục D và bảng "trước/sau biến thể" ở mục B).

Cách chạy:
    python detector_rule.py --dataset dataset.csv --out rule_predictions.csv
"""
import argparse
import re

import pandas as pd

STANDARD_PARENTS = {"explorer.exe", "cmd.exe", "powershell.exe", "svchost.exe", "services.exe"}


def _s(v) -> str:
    """Ép về string an toàn, kể cả khi giá trị là NaN/float."""
    if pd.isna(v):
        return ""
    return str(v)


def certutil_rule(row: pd.Series) -> tuple[bool, str]:
    """Trả về (is_suspicious, lý_do). Rỗng nếu không khớp luật nào."""
    cmd = _s(row.get("CommandLine")).lower()
    reasons = []

    if row.get("cmdline_has_urlcache"):
        reasons.append("urlcache (ingress tool transfer)")

    if row.get("is_renamed"):
        reasons.append("binary bị đổi tên")

    parent = _s(row.get("parent_name")).lower()
    if parent and parent not in STANDARD_PARENTS:
        reasons.append(f"parent bất thường ({parent})")

    if row.get("cmdline_has_decode") and row.get("cmdline_target_in_userwritable"):
        reasons.append("decode ghi vào thư mục user-writable")

    return (len(reasons) > 0, "; ".join(reasons))


def mshta_rule(row: pd.Series) -> tuple[bool, str]:
    cmd = _s(row.get("CommandLine"))
    cmd_lower = cmd.lower()
    reasons = []

    if row.get("cmdline_has_url"):
        reasons.append("có URL từ xa")

    # Vị trí "tin cậy" quy ước trong lab: Program Files. Thực tế nên mở rộng
    # theo whitelist nội bộ (đường dẫn HTA được ký số, hoặc do IT triển khai).
    if "program files" not in cmd_lower:
        reasons.append("file .hta không nằm trong Program Files")

    # Case bất thường quanh chữ "mshta" (ví dụ V01: "MsHtA.eXe").
    # Lưu ý: KHÔNG dùng số lượng khoảng trắng làm tiêu chí — cách shell/PowerShell
    # dựng câu lệnh lồng nhau có thể tự nhiên sinh ra khoảng trắng thừa trong các
    # lệnh hoàn toàn hợp lệ (gặp ở B05 khi kiểm thử trên dữ liệu thật), gây
    # false positive dù không có ý định tấn công.
    m = re.search(r"mshta\.exe", cmd, flags=re.IGNORECASE)
    if m and m.group(0) != "mshta.exe" and m.group(0) != "MSHTA.EXE":
        reasons.append("case bất thường trong tên lệnh")

    parent = _s(row.get("parent_name")).lower()
    if parent == "powershell.exe" and row.get("cmdline_has_url"):
        reasons.append("bị gọi qua powershell kèm URL (chain)")

    return (len(reasons) > 0, "; ".join(reasons))


def apply_rule(row: pd.Series) -> tuple[bool, str]:
    original = _s(row.get("original_filename")).lower()
    if original == "certutil.exe":
        return certutil_rule(row)
    if original == "mshta.exe":
        return mshta_rule(row)
    return (False, "binary ngoài phạm vi rule")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dataset", required=True)
    ap.add_argument("--out", default="rule_predictions.csv")
    args = ap.parse_args()

    df = pd.read_csv(args.dataset)
    results = df.apply(apply_rule, axis=1, result_type="expand")
    df["rule_flag"] = results[0]
    df["rule_reason"] = results[1]

    y_true = (df["label"] != "benign").astype(int)
    y_pred = df["rule_flag"].astype(int)

    tp = int(((y_true == 1) & (y_pred == 1)).sum())
    fp = int(((y_true == 0) & (y_pred == 1)).sum())
    fn = int(((y_true == 1) & (y_pred == 0)).sum())
    tn = int(((y_true == 0) & (y_pred == 0)).sum())

    precision = tp / (tp + fp) if (tp + fp) else 0.0
    recall = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * precision * recall / (precision + recall) if (precision + recall) else 0.0
    fpr = fp / (fp + tn) if (fp + tn) else 0.0

    print("== Kết quả Lớp 1 (Rule-based) ==")
    print(f"TP={tp}  FP={fp}  FN={fn}  TN={tn}")
    print(f"Precision={precision:.3f}  Recall={recall:.3f}  F1={f1:.3f}  FPR={fpr:.3f}")

    print("\n== Theo từng scenario_id (để làm bảng mục B 'trước/sau biến thể') ==")
    summary = (
        df.groupby(["scenario_id", "label"])["rule_flag"]
        .agg(["sum", "count"])
        .rename(columns={"sum": "flagged", "count": "total"})
    )
    summary["flag_rate"] = (summary["flagged"] / summary["total"]).round(3)
    print(summary)

    print("\n== False Positives (benign bị flag nhầm) ==")
    fp_rows = df[(y_true == 0) & (y_pred == 1)]
    if len(fp_rows):
        print(fp_rows[["scenario_id", "CommandLine", "rule_reason"]].to_string(index=False))
    else:
        print("(không có)")

    print("\n== False Negatives (malicious bị bỏ sót) ==")
    fn_rows = df[(y_true == 1) & (y_pred == 0)]
    if len(fn_rows):
        print(fn_rows[["scenario_id", "CommandLine"]].to_string(index=False))
    else:
        print("(không có)")

    df.to_csv(args.out, index=False)
    print(f"\nĐã ghi {args.out}")


if __name__ == "__main__":
    main()