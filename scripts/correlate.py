"""
correlate.py — Lớp 3 (Chain/Graph correlation) của detector D05.

Khác với Lớp 1 (rule tĩnh trên CommandLine) và Lớp 2 (ML trên đặc trưng
tĩnh của từng event), lớp này nhìn vào HÀNH VI THỰC TẾ xảy ra sau khi
LOLBin khởi chạy, bằng cách dựng cây tiến trình (ProcessGuid/ParentProcessGuid)
và tương quan với EID 3 (network) và EID 11 (file create) trong cùng
cửa sổ thời gian:
  1) Chuỗi 2 tầng bất thường (ví dụ cmd -> powershell -> mshta)
  2) Có kết nối mạng thật trong vòng N giây sau khi tiến trình khởi chạy
  3) Có file được ghi vào thư mục user-writable trong cùng cửa sổ
  4) Có tiến trình con được sinh ra từ chính LOLBin (chain tiếp diễn)

PHẢI chạy từ CÙNG thư mục với parse_label.py (import lại các hàm đọc/gộp
log và gán nhãn, để không lặp code và đảm bảo nhất quán với dataset.csv).

Cách chạy:
    python correlate.py --data-dir "D:/HK5_2026/NT230/Project/D05_data" \
        --window-seconds 30 --out chain_predictions.csv
"""
import argparse
from pathlib import Path

import pandas as pd

from parse_label import load_all_sysmon, load_ground_truth, load_background_windows, label_events


def _name(path) -> str:
    if not path or pd.isna(path):
        return ""
    return str(path).split("\\")[-1].lower()


# Thư mục được coi là "đích đáng ngờ" khi LOLBin ghi file vào đó.
# \markers\ là nơi PoC/marker thật sự ghi dấu vết (vd mshta_marker.txt) -> giữ lại.
USER_WRITABLE_MARKERS = ("\\users\\", "\\temp\\", "\\public\\", "\\appdata\\", "\\markers\\")
# Loại trừ các đường dẫn thuộc hạ tầng kiểm thử của CHÍNH runner.ps1 (không phải
# hành vi của LOLBin): ground_truth.csv được ghi SAU MỌI scenario bất kể benign
# hay malicious, và \logs\ \out\ là nơi chứa log/kết quả benign (vd certutil -encode).
# Nếu không loại trừ, mọi scenario đều bị flag oan vì chính log của bài lab.
EXCLUDED_FILE_MARKERS = ("ground_truth.csv", "\\d05_lab\\logs\\", "\\d05_lab\\out\\")

# Tiến trình con được Windows tự sinh ra cho console app chạy ẩn (-WindowStyle
# Hidden) để làm host console, không liên quan tới hành vi LOLBin -> bỏ qua.
BENIGN_CHILD_IMAGES = ("conhost.exe",)


def build_index(all_sysmon: pd.DataFrame):
    proc_events = all_sysmon[all_sysmon["EventId"] == 1].copy()
    # Có thể có ProcessGuid trùng nếu khử trùng lặp không hoàn hảo -> giữ dòng đầu.
    proc_by_guid = proc_events.drop_duplicates(subset=["ProcessGuid"]).set_index("ProcessGuid", drop=False)
    net = all_sysmon[all_sysmon["EventId"] == 3].copy()
    files = all_sysmon[all_sysmon["EventId"] == 11].copy()
    return proc_by_guid, net, files, proc_events


def grandparent_image(proc_by_guid: pd.DataFrame, parent_guid) -> str:
    if not parent_guid or pd.isna(parent_guid) or parent_guid not in proc_by_guid.index:
        return ""
    row = proc_by_guid.loc[parent_guid]
    return str(row.get("ParentImage", "") or "")


def chain_score(ev: pd.Series, proc_by_guid, net, files, proc_events, window_seconds: int):
    reasons = []
    guid = ev["ProcessGuid"]
    t0 = ev["Time"]
    t1 = t0 + pd.Timedelta(seconds=window_seconds)

    # 1) Chuỗi 2 tầng bất thường, ví dụ cmd -> powershell -> mshta.
    #    Layer 1 chỉ thấy parent trực tiếp (powershell); layer này đi thêm 1
    #    tầng để thấy powershell đó lại được sinh ra từ đâu.
    gp_image = grandparent_image(proc_by_guid, ev.get("ParentProcessGuid"))
    gp_name = _name(gp_image)
    parent_name = _name(ev.get("ParentImage"))
    cmd_lower = str(ev.get("CommandLine", "") or "").lower()
    has_url_or_urlcache = ("http://" in cmd_lower or "https://" in cmd_lower or "urlcache" in cmd_lower)
    # Chỉ tính là đáng ngờ khi chuỗi 2 tầng ĐI KÈM có URL/urlcache trong lệnh.
    # Lý do: toàn bộ 13 scenario trong lab đều được gọi từ cùng 1 phiên
    # PowerShell/cmd (runner.ps1), nên ai cũng có dạng tổ tiên cmd<->powershell
    # dù không hề đáng ngờ -> nếu dùng độc lập sẽ flag oan toàn bộ benign.
    # Thêm điều kiện URL giúp chỉ bắt đúng chuỗi THẬT SỰ dùng để tải/thực thi
    # nội dung từ xa (ví dụ V04: cmd -> powershell -> mshta kèm URL).
    if parent_name in ("powershell.exe", "cmd.exe") and gp_name and gp_name != "explorer.exe" and has_url_or_urlcache:
        reasons.append(f"chuỗi 2 tầng bất thường kèm URL ({gp_name} -> {parent_name})")

    # 2) Có kết nối mạng thật trong cửa sổ sau khi tiến trình khởi chạy.
    net_hit = net[(net["ProcessGuid"] == guid) & (net["Time"] >= t0) & (net["Time"] <= t1)]
    if len(net_hit):
        reasons.append(f"{len(net_hit)} kết nối mạng trong {window_seconds}s")

    # 3) Có file được ghi vào thư mục user-writable trong cùng cửa sổ.
    file_hit = files[(files["ProcessGuid"] == guid) & (files["Time"] >= t0) & (files["Time"] <= t1)]
    if len(file_hit):
        targets = file_hit.get("TargetFilename", pd.Series(dtype=str)).astype(str).str.lower()
        # Loại các đường dẫn thuộc hạ tầng test (ground_truth.csv, \logs\, \out\)
        # trước khi xét marker, để không tự flag nhầm vì chính log của bài lab.
        targets = targets[~targets.apply(lambda p: any(m in p for m in EXCLUDED_FILE_MARKERS))]
        if targets.apply(lambda p: any(m in p for m in USER_WRITABLE_MARKERS)).any():
            reasons.append("ghi file vào thư mục user-writable")

    # 4) Tiến trình con được sinh ra từ chính LOLBin trong cửa sổ (chain tiếp diễn).
    child_hit = proc_events[
        (proc_events["ParentProcessGuid"] == guid) & (proc_events["Time"] >= t0) & (proc_events["Time"] <= t1)
    ]
    if len(child_hit):
        child_images = child_hit.get("Image", pd.Series(dtype=str)).astype(str).str.lower()
        # Bỏ qua conhost.exe: Windows tự sinh tiến trình này để làm console host
        # cho app chạy ở chế độ ẩn (-WindowStyle Hidden), không phải hành vi LOLBin.
        real_children = child_hit[~child_images.apply(lambda p: any(p.endswith(b) for b in BENIGN_CHILD_IMAGES))]
        if len(real_children):
            reasons.append(f"sinh {len(real_children)} tiến trình con")

    return len(reasons), "; ".join(reasons)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", required=True)
    ap.add_argument("--window-seconds", type=int, default=30)
    ap.add_argument("--min-score", type=int, default=1, help="Số tín hiệu tối thiểu để flag")
    ap.add_argument("--out", default="chain_predictions.csv")
    args = ap.parse_args()

    data_dir = Path(args.data_dir)

    print("== Đọc và gộp toàn bộ Sysmon logs (process + network + file) ==")
    all_sysmon = load_all_sysmon(data_dir)
    all_sysmon["Time"] = pd.to_datetime(all_sysmon["Time"], utc=True, errors="coerce")
    all_sysmon = all_sysmon.dropna(subset=["Time"])

    print("\n== Đọc ground truth + background windows ==")
    gt = load_ground_truth(data_dir)
    bg = load_background_windows(data_dir)

    print("\n== Gán nhãn các event LOLBin ==")
    labeled = label_events(all_sysmon, gt, bg)
    labeled = labeled[labeled["label"] != "unlabeled"].copy()
    labeled["Time"] = pd.to_datetime(labeled["Time"], utc=True)

    print("\n== Dựng chỉ mục tiến trình để tra cứu nhanh ==")
    proc_by_guid, net, files, proc_events = build_index(all_sysmon)
    print(f"  process-create: {len(proc_events)} | network: {len(net)} | file-create: {len(files)}")

    print(f"\n== Tính điểm chuỗi (cửa sổ {args.window_seconds}s) ==")
    scores, reasons = [], []
    for _, ev in labeled.iterrows():
        s, r = chain_score(ev, proc_by_guid, net, files, proc_events, args.window_seconds)
        scores.append(s)
        reasons.append(r)
    labeled["chain_score"] = scores
    labeled["chain_reason"] = reasons
    labeled["chain_flag"] = (labeled["chain_score"] >= args.min_score).astype(int)

    y_true = (labeled["label"] != "benign").astype(int)
    y_pred = labeled["chain_flag"]

    tp = int(((y_true == 1) & (y_pred == 1)).sum())
    fp = int(((y_true == 0) & (y_pred == 1)).sum())
    fn = int(((y_true == 1) & (y_pred == 0)).sum())
    tn = int(((y_true == 0) & (y_pred == 0)).sum())
    precision = tp / (tp + fp) if (tp + fp) else 0.0
    recall = tp / (tp + fn) if (tp + fn) else 0.0
    f1 = 2 * precision * recall / (precision + recall) if (precision + recall) else 0.0
    fpr = fp / (fp + tn) if (fp + tn) else 0.0

    print("\n== Kết quả Lớp 3 (Chain/Graph) ==")
    print(f"TP={tp}  FP={fp}  FN={fn}  TN={tn}")
    print(f"Precision={precision:.3f}  Recall={recall:.3f}  F1={f1:.3f}  FPR={fpr:.3f}")

    print("\n== Theo từng scenario_id ==")
    summary = (
        labeled.groupby(["scenario_id", "label"])["chain_flag"]
        .agg(["sum", "count"])
        .rename(columns={"sum": "flagged", "count": "total"})
    )
    summary["flag_rate"] = (summary["flagged"] / summary["total"]).round(3)
    print(summary)

    nonempty = labeled[labeled["chain_reason"] != ""]
    print("\n== Phân bố lý do (chain_reason không rỗng) ==")
    if len(nonempty):
        print(nonempty["chain_reason"].value_counts().head(20))
    else:
        print("(không có event nào có tín hiệu chuỗi)")

    labeled.to_csv(args.out, index=False)
    print(f"\nĐã ghi {args.out}")


if __name__ == "__main__":
    main()