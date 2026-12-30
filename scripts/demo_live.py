"""
demo_live.py - Chay thu nghiem 3 lop (Rule + ML + Chain) tren tung truong hop cu the.

Cach chay (trong thu muc scripts):
    $env:PYTHONUTF8="1"
    python demo_live.py                  # Chay 4 truong hop mau (B01, B04, V02, V04)
    python demo_live.py --interactive    # Nhap tay 1 lenh bat ky de test Lop 1 + Lop 2
"""
import argparse
import os
from pathlib import Path

import joblib
import pandas as pd

import correlate as C
import detector_rule as R
import parse_label as P
import train as T

os.system("")
GREEN = "\033[92m"
RED = "\033[91m"
YELLOW = "\033[93m"
CYAN = "\033[96m"
BOLD = "\033[1m"
RESET = "\033[0m"

DEFAULT_DATA_DIR = Path(__file__).resolve().parent.parent / "D05_data"
DEFAULT_DATASET = Path(__file__).resolve().parent / "dataset.csv"
DEFAULT_MODEL = Path(__file__).resolve().parent / "model.joblib"


def badge(flag: bool) -> str:
    return f"{RED}Cảnh báo{RESET}" if flag else f"{GREEN}An toàn{RESET}"


def show_case(title: str, row: pd.Series, ev_sysmon, model_bundle, chain_ctx):
    proc_by_guid, net, files, proc_events = chain_ctx

    print(f"\n{CYAN}{BOLD}== {title} =={RESET}")
    print(f"  Image            : {row['Image']}")
    print(f"  OriginalFileName : {row['original_filename']} (is_renamed={row['is_renamed']})")
    print(f"  ParentImage      : {row['parent_name']}")
    print(f"  CommandLine      : {row['CommandLine']}")

    r_flag, r_reason = R.apply_rule(row)
    r_text = r_reason if r_reason else "không khớp luật nào"
    print(f"  Lớp 1 (Rule)     : {badge(bool(r_flag))} - {r_text}")

    X_one = T.build_feature_matrix(pd.DataFrame([row]), train_columns=model_bundle["columns"])
    ml_proba = float(model_bundle["model"].predict_proba(X_one)[0, 1])
    ml_flag = bool(model_bundle["model"].predict(X_one)[0])
    print(f"  Lớp 2 (ML)       : {badge(ml_flag)} - xác suất độc hại {ml_proba * 100:.1f}%")

    if ev_sysmon is not None:
        c_score, c_reason = C.chain_score(ev_sysmon, proc_by_guid, net, files, proc_events, 30)
        c_flag = c_score >= 1
        c_text = f"score={c_score} ({c_reason})" if c_reason else "score=0 (không có tín hiệu chuỗi trong 30s)"
        print(f"  Lớp 3 (Chain 30s): {badge(c_flag)} - {c_text}")
        votes = int(r_flag) + int(ml_flag) + int(c_flag)
        total = 3
        ens_maj = votes >= 2
    else:
        print(f"  Lớp 3 (Chain 30s): {YELLOW}Bỏ qua{RESET} - chế độ nhập tay chưa có log EID 3/11")
        votes = int(r_flag) + int(ml_flag)
        total = 2
        ens_maj = votes >= 1

    if ens_maj:
        print(f"  Kết luận Ensemble: {RED}{BOLD}Nghi ngờ lạm dụng LOLBin ({votes}/{total} lớp báo){RESET}")
    else:
        print(f"  Kết luận Ensemble: {GREEN}{BOLD}Hành vi hợp lệ ({votes}/{total} lớp báo){RESET}")


SCENARIO_DESC = {
    "B01": "Benign (B01): băm file bằng certutil -hashfile (held-out)",
    "B02": "Benign (B02): xem kho chứng chỉ certutil -store My",
    "B03": "Benign (B03): mã hóa Base64 bằng certutil -encode",
    "B04": "Benign (B04): mở file .hta hợp lệ trong Program Files",
    "B05": "Benign (B05): mở file .hta trong Program Files qua cmd.exe",
    "BG":  "Benign (BG): thao tác nền thủ công (held-out)",
    "P01": "PoC (P01): mshta mở file .hta cục bộ ngoài Program Files (held-out)",
    "P02": "PoC (P02): mshta tải .hta trực tiếp từ URL",
    "P03": "PoC (P03): certutil -urlcache tải file từ URL",
    "P04": "PoC (P04): certutil -decode ghi vào Users\\Public",
    "V01": "Biến thể (V01): mshta đổi chữ hoa/thường (MsHtA.eXe)",
    "V02": "Biến thể (V02): đổi tên certutil.exe thành cu.exe + tải URL (held-out)",
    "V03": "Biến thể (V03): giả mạo tiến trình cha winword.exe gọi certutil",
    "V04": "Biến thể (V04): chuỗi 2 tầng cmd -> powershell -> mshta kèm URL",
}


def run_demo_cases(data_dir: Path, dataset_path: Path, model_path: Path, selected=None):
    print("Đang nạp mô hình ML và dữ liệu Sysmon...")
    df = pd.read_csv(dataset_path)
    model_bundle = joblib.load(model_path)

    all_sysmon = P.load_all_sysmon(data_dir)
    all_sysmon["Time"] = pd.to_datetime(all_sysmon["Time"], utc=True, errors="coerce")
    all_sysmon = all_sysmon.dropna(subset=["Time"])
    chain_ctx = C.build_index(all_sysmon)
    proc_by_guid = chain_ctx[0]

    if not selected:
        sids = ["B01", "B04", "V02", "V04"]
    elif len(selected) == 1 and selected[0].lower() == "all":
        sids = list(SCENARIO_DESC.keys())
    else:
        sids = [s.upper() for s in selected]

    for idx, sid in enumerate(sids, start=1):
        sub = df[df["scenario_id"] == sid]
        if sub.empty:
            print(f"\nKhông tìm thấy kịch bản '{sid}' trong dataset.csv")
            continue
        row = sub.iloc[0]
        guid = row["ProcessGuid"]
        ev_sysmon = proc_by_guid.loc[guid] if guid in proc_by_guid.index else None
        desc = SCENARIO_DESC.get(sid, f"Kịch bản ({sid})")
        show_case(f"TH {idx} - {desc}", row, ev_sysmon, model_bundle, chain_ctx)

    print(f"\nHoàn tất kiểm thử {len(sids)} trường hợp.")


def run_interactive(model_path: Path):
    model_bundle = joblib.load(model_path)
    print("\n== Kiểm thử nhập tay (Lớp 1 Rule + Lớp 2 ML) ==")
    image = input("Image path (mặc định mshta.exe): ").strip() or r"C:\Windows\System32\mshta.exe"
    original = input("OriginalFileName (CertUtil.exe / MSHTA.EXE): ").strip() or "MSHTA.EXE"
    cmdline = input("CommandLine: ").strip()
    parent = input("ParentImage (mặc định powershell.exe): ").strip() or r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"

    fake_ev = pd.Series({
        "Image": image,
        "OriginalFileName": original,
        "CommandLine": cmdline,
        "ParentImage": parent,
        "ParentCommandLine": parent,
        "CurrentDirectory": r"C:\Users\Public\\",
        "IntegrityLevel": "High",
        "User": r"LOLBINS\admin",
    })
    feats = P.extract_features(fake_ev)
    row = pd.Series({**fake_ev.to_dict(), **feats})
    show_case("TH nhập tay", row, None, model_bundle, (None, None, None, None))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data-dir", type=Path, default=DEFAULT_DATA_DIR)
    ap.add_argument("--dataset", type=Path, default=DEFAULT_DATASET)
    ap.add_argument("--model", type=Path, default=DEFAULT_MODEL)
    ap.add_argument("--cases", nargs="+", help="Chon kich ban muon chay, vd: --cases B05 P01 V03 (hoac --cases all)")
    ap.add_argument("--interactive", action="store_true", help="Nhap tay 1 lenh bat ky de test Lop 1 + Lop 2")
    args = ap.parse_args()

    if args.interactive:
        run_interactive(args.model)
    else:
        run_demo_cases(args.data_dir, args.dataset, args.model, args.cases)


if __name__ == "__main__":
    main()
