"""
parse_label.py — Gộp log Sysmon (JSONL) từ nhiều batch, khử trùng lặp,
gán nhãn theo ground_truth.csv, và xuất dataset.csv cho D05.

Cách chạy (ở máy host, đã cài: pip install pandas):
    python parse_label.py --data-dir "D:/HK5_2026/NT230/Project/D05_data" --out dataset.csv

Cấu trúc thư mục --data-dir mong đợi:
    D05_data/
      batch1/sysmon_batch1.jsonl, ground_truth_batch1.csv
      batch2/sysmon_batch2.jsonl, ground_truth_batch2.csv
      batch3/sysmon_batch3.jsonl, ground_truth_batch3.csv   (có lẫn batch2, sẽ tự lọc)
      background/sysmon_background.jsonl, background_window.csv
"""
import argparse
import json
import re
from pathlib import Path

import pandas as pd

LOLBINS = {"certutil.exe", "mshta.exe"}


def load_jsonl(path: Path) -> pd.DataFrame:
    """Đọc 1 file JSONL (mỗi dòng 1 JSON object) thành DataFrame."""
    rows = []
    with open(path, "r", encoding="utf-8", errors="ignore") as f:
        for line in f:
            line = line.strip()
            if not line:
                continue
            try:
                rows.append(json.loads(line))
            except json.JSONDecodeError:
                continue
    if not rows:
        return pd.DataFrame()
    df = pd.DataFrame(rows)
    df["_source_file"] = path.name
    return df


def load_all_sysmon(data_dir: Path) -> pd.DataFrame:
    """Gộp mọi file sysmon_*.jsonl tìm thấy trong data_dir (đệ quy)."""
    frames = []
    for p in sorted(data_dir.rglob("sysmon_*.jsonl")):
        df = load_jsonl(p)
        if not df.empty:
            print(f"  đọc {p} -> {len(df)} dòng")
            frames.append(df)
    if not frames:
        raise SystemExit("Không tìm thấy file sysmon_*.jsonl nào trong " + str(data_dir))
    all_df = pd.concat(frames, ignore_index=True, sort=False)

    # Khử trùng lặp: mỗi event Sysmon thật là duy nhất theo (EventId, ProcessGuid, Time).
    # batch3 bị lẫn batch2 (cùng revert từ 1 snapshot) nên sẽ tạo ra các dòng y hệt nhau
    # ở 2 file khác nhau -> loại bỏ ở đây.
    key_cols = [c for c in ["EventId", "ProcessGuid", "Time"] if c in all_df.columns]
    before = len(all_df)
    all_df = all_df.drop_duplicates(subset=key_cols, keep="first")
    print(f"Khử trùng lặp: {before} -> {len(all_df)} dòng (loại {before - len(all_df)})")
    return all_df


def load_ground_truth(data_dir: Path) -> pd.DataFrame:
    """Gộp mọi file ground_truth*.csv, khử trùng lặp theo run_id."""
    frames = []
    for p in sorted(data_dir.rglob("ground_truth*.csv")):
        try:
            df = pd.read_csv(p)
        except Exception as e:
            print(f"  bỏ qua {p}: {e}")
            continue
        print(f"  đọc {p} -> {len(df)} dòng")
        frames.append(df)
    if not frames:
        raise SystemExit("Không tìm thấy file ground_truth*.csv nào.")
    gt = pd.concat(frames, ignore_index=True, sort=False)
    before = len(gt)
    gt = gt.drop_duplicates(subset=["run_id"], keep="first")
    print(f"Ground truth khử trùng lặp: {before} -> {len(gt)} dòng")
    gt["start_utc"] = pd.to_datetime(gt["start_utc"], utc=True)
    gt["end_utc"] = pd.to_datetime(gt["end_utc"], utc=True)
    return gt


def load_background_windows(data_dir: Path) -> pd.DataFrame:
    """Đọc background_window.csv (cột: batch,start_utc,end_utc), nếu có."""
    frames = []
    for p in sorted(data_dir.rglob("background_window*.csv")):
        try:
            df = pd.read_csv(p, header=None, names=["batch", "start_utc", "end_utc"])
        except Exception as e:
            print(f"  bỏ qua {p}: {e}")
            continue
        frames.append(df)
    if not frames:
        return pd.DataFrame(columns=["batch", "start_utc", "end_utc"])
    bg = pd.concat(frames, ignore_index=True)
    bg["start_utc"] = pd.to_datetime(bg["start_utc"], utc=True)
    bg["end_utc"] = pd.to_datetime(bg["end_utc"], utc=True)
    return bg


def is_renamed(image: str, original_filename: str) -> bool:
    if not image or not original_filename:
        return False
    img_name = image.split("\\")[-1].lower()
    orig = original_filename.lower()
    # OriginalFileName không có đuôi .exe trong một số trường hợp certutil ghi "CertUtil.exe"
    return img_name != orig and not img_name.startswith(orig.replace(".exe", ""))


def extract_features(row: pd.Series) -> dict:
    cmdline = str(row.get("CommandLine", "") or "")
    parent_image = str(row.get("ParentImage", "") or "")
    parent_cmd = str(row.get("ParentCommandLine", "") or "")
    image = str(row.get("Image", "") or "")
    original = str(row.get("OriginalFileName", "") or "")
    cur_dir = str(row.get("CurrentDirectory", "") or "")

    cmd_lower = cmdline.lower()
    parent_lower = parent_image.lower()

    STANDARD_PARENTS = ("explorer.exe", "cmd.exe", "powershell.exe")

    return {
        "original_filename": original,
        "is_renamed": is_renamed(image, original),
        "path_is_system32": "\\windows\\system32\\" in image.lower(),
        "path_is_programfiles": "\\program files\\" in image.lower(),
        "path_is_userwritable": any(
            s in image.lower() for s in ["\\users\\", "\\temp\\", "\\public\\", "\\appdata\\"]
        ),
        "cmdline_length": len(cmdline),
        "cmdline_has_url": bool(re.search(r"https?://", cmd_lower)),
        "cmdline_has_urlcache": "urlcache" in cmd_lower,
        "cmdline_has_decode": "-decode" in cmd_lower,
        "cmdline_has_encode": "-encode" in cmd_lower,
        "cmdline_has_hashfile": "-hashfile" in cmd_lower,
        "cmdline_has_store": "-store" in cmd_lower,
        "cmdline_target_in_userwritable": any(
            s in cmd_lower for s in ["\\users\\public\\", "\\temp\\", "\\users\\"]
        ),
        "parent_name": parent_image.split("\\")[-1].lower() if parent_image else "",
        "parent_is_standard": any(parent_lower.endswith(p) for p in STANDARD_PARENTS),
        "parent_cmdline_length": len(parent_cmd),
        "current_dir_is_lab_or_user": any(
            s in cur_dir.lower() for s in ["\\d05_lab\\", "\\users\\"]
        ),
        "integrity_level": str(row.get("IntegrityLevel", "") or ""),
        "user": str(row.get("User", "") or ""),
    }


def label_events(sysmon: pd.DataFrame, gt: pd.DataFrame, bg: pd.DataFrame) -> pd.DataFrame:
    sysmon = sysmon.copy()
    sysmon["Time"] = pd.to_datetime(sysmon["Time"], utc=True, errors="coerce")
    sysmon = sysmon.dropna(subset=["Time"])

    # Chỉ xét EventId == 1 (process create) của 2 LOLBin mục tiêu.
    proc = sysmon[sysmon["EventId"] == 1].copy()
    proc["original_lower"] = proc.get("OriginalFileName", "").astype(str).str.lower()
    proc = proc[proc["original_lower"].isin(LOLBINS)].copy()
    print(f"Số event process-create của mshta/certutil: {len(proc)}")

    labels = []
    scenario_ids = []
    run_ids = []
    batches = []

    # Sắp theo thời gian cho tra cứu nhanh (dùng vòng lặp đơn giản vì số lượng không lớn).
    gt_sorted = gt.sort_values("start_utc").reset_index(drop=True)

    for _, ev in proc.iterrows():
        t = ev["Time"]
        match = gt_sorted[(gt_sorted["start_utc"] <= t) & (t <= gt_sorted["end_utc"])]
        if len(match) >= 1:
            m = match.iloc[0]
            labels.append(m["label"])
            scenario_ids.append(m["scenario_id"])
            run_ids.append(m["run_id"])
            batches.append(m["batch"])
            continue

        # Không khớp cửa sổ PoC nào -> kiểm tra có nằm trong cửa sổ "background" không.
        in_bg = False
        if not bg.empty:
            bgm = bg[(bg["start_utc"] <= t) & (t <= bg["end_utc"])]
            in_bg = len(bgm) >= 1

        if in_bg:
            labels.append("benign")
            scenario_ids.append("BG")
            run_ids.append("")
            batches.append("background")
        else:
            # Ngoài mọi cửa sổ đã biết -> coi là nhiễu nền (không dùng để train/test),
            # đánh dấu rõ để lọc ra sau.
            labels.append("unlabeled")
            scenario_ids.append("")
            run_ids.append("")
            batches.append("")

    proc["label"] = labels
    proc["scenario_id"] = scenario_ids
    proc["run_id"] = run_ids
    proc["batch"] = batches

    print("Phân bố nhãn:")
    print(proc["label"].value_counts())

    return proc


def build_dataset(labeled: pd.DataFrame) -> pd.DataFrame:
    feats = labeled.apply(extract_features, axis=1, result_type="expand")
    out = pd.concat(
        [
            labeled[
                [
                    "Time",
                    "ProcessGuid",
                    "ParentProcessGuid",
                    "Image",
                    "CommandLine",
                    "batch",
                    "run_id",
                    "scenario_id",
                    "label",
                ]
            ].reset_index(drop=True),
            feats.reset_index(drop=True),
        ],
        axis=1,
    )
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", required=True, help="Thư mục chứa batch1/batch2/batch3/background")
    ap.add_argument("--out", default="dataset.csv")
    ap.add_argument("--keep-unlabeled", action="store_true",
                     help="Giữ lại các dòng 'unlabeled' trong file xuất (mặc định: loại bỏ)")
    args = ap.parse_args()

    data_dir = Path(args.data_dir)

    print("== Đọc Sysmon logs ==")
    sysmon = load_all_sysmon(data_dir)

    print("\n== Đọc ground truth ==")
    gt = load_ground_truth(data_dir)

    print("\n== Đọc cửa sổ background (nếu có) ==")
    bg = load_background_windows(data_dir)
    if bg.empty:
        print("  (không có background_window.csv, bỏ qua)")

    print("\n== Gán nhãn ==")
    labeled = label_events(sysmon, gt, bg)

    if not args.keep_unlabeled:
        n_before = len(labeled)
        labeled = labeled[labeled["label"] != "unlabeled"]
        print(f"Loại bỏ 'unlabeled': {n_before} -> {len(labeled)} dòng")

    print("\n== Trích đặc trưng và xuất dataset ==")
    dataset = build_dataset(labeled)
    dataset.to_csv(args.out, index=False, encoding="utf-8")
    print(f"Đã ghi {len(dataset)} dòng vào {args.out}")

    print("\nTổng kết theo scenario_id:")
    print(dataset.groupby(["scenario_id", "label"]).size())


if __name__ == "__main__":
    main()