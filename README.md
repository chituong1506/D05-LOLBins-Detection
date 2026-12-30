# D05 — LOLBins Abuse Detection (mshta.exe / certutil.exe, MITRE T1218)

Hướng dẫn tái lập toàn bộ pipeline: dựng lab → thu dữ liệu → gán nhãn → detector 3 lớp → đánh giá.

## 1. Môi trường

| Thành phần | Cấu hình |
|---|---|
| Hypervisor | VMware Workstation |
| VM | Windows 10 x64, tên `LOLBins`, 2 vCPU, 4 GB RAM, 60 GB đĩa |
| Vị trí VM | `D:\Virtual Machines\LOLBins` |
| Mạng VM | Host-only (VMnet1), dải `192.168.153.0/24`. Host = `192.168.153.1` |
| Tài khoản VM | `admin` (Administrator, local) |
| Timezone VM | UTC (để khớp `UtcTime` trong log Sysmon) |
| Sysmon | `C:\Sysmon\Sysmon64.exe`, cấu hình `C:\D05_Lab\tools\sysmonconfig.xml` (ghi toàn bộ process-create, không lọc, để có đủ nền benign) |
| Windows Defender | Real-time Protection + Behavior Monitoring đã **tắt** (lý do: xem mục 6) |
| Thư mục dự án (host) | `D:\HK5_2026\NT230\Project\` |

### Snapshot VM
- `S0_CLEAN_BASE` — Windows vừa cài xong
- `S1_LOGGING_READY` — đã cài Sysmon, bật audit, cấu hình mạng
- `S2_SCRIPTS_READY` — đã có `runner.ps1`, `samples/`, `helpdesk.hta`

## 2. Cấu trúc thư mục

```
D:\HK5_2026\NT230\Project\
├── README.md                  — Hướng dẫn tổng quan & tái lập
├── KET_QUA_CHI_TIET.md        — Nhật ký kết quả v1 → v2, Ablation & SHAP
├── SAFETY_CHECKLIST.md        — Danh mục kiểm soát an toàn phòng lab
├── D05_data\                  — Log Sysmon & ground truth gốc (batch1..4 + background)
├── lab\                       — [CHỈ CHẠY TRONG VM CÔ LẬP]
│   ├── runner.ps1             — Script chạy 13 kịch bản tự động
│   ├── sysmonconfig.xml       — Cấu hình Sysmon (schema 4.90)
│   └── admin_tool.hta         — Mẫu HTA vô hại chỉ ghi marker text
├── scripts\                   — Pipeline phát hiện 3 lớp phía Host & đầu ra CSV/model
│   ├── parse_label.py         — Gộp log, gán nhãn, xuất dataset.csv
│   ├── detector_rule.py       — Lớp 1: rule tĩnh trên CommandLine
│   ├── train.py               — Lớp 2: RandomForest, chia theo scenario_id
│   ├── correlate.py           — Lớp 3: chain/graph correlation (30s)
│   ├── evaluate.py            — Tổng hợp & so sánh 3 lớp
│   ├── ablation.py            — Ablation Study trên 3 lớp
│   ├── shap_explain.py        — Giải thích mô hình bằng SHAP
│   ├── eval_robustness.py     — Kiểm định 20-seed, LOSO, ablation \markers\ & EID 22
│   ├── demo_live.py           — Demo kiểm thử trực tiếp 3 lớp
│   └── dataset.csv, model.joblib, *_predictions*.csv, comparison_report.csv
├── figures\                   — Toàn bộ sơ đồ, ảnh thực nghiệm thật & biểu đồ SHAP
├── docs\                      — Báo cáo đồ án (.docx) và slide thuyết trình (.pptx)
└── tools\                     — Script sinh báo cáo, sơ đồ và slide
```

Trong VM: `C:\D05_Lab\{tools, samples, markers, logs, scripts, out}`.

## 3. Thu dữ liệu (trong VM)

### 3.1. Kịch bản
13 scenario, chia 3 nhóm:

| Nhóm | ID | Mô tả |
|---|---|---|
| Benign | B01 | `certutil -hashfile` |
| Benign | B02 | `certutil -store My` |
| Benign | B03 | `certutil -encode` (ghi vào `D05_Lab\out`) |
| Benign | B04 | `mshta` mở file `.hta` nội bộ trong `Program Files` |
| Benign | B05 | như B04, gọi qua `cmd.exe` |
| Benign (nền) | BG | thao tác tay 20-30 phút (Notepad, Calculator, `ipconfig`, `whoami`, vài lệnh LOLBin đúng mục đích) |
| PoC | P01 | `mshta` mở `.hta` cục bộ trong `D05_Lab` (ghi marker) |
| PoC | P02 | `mshta` tải `.hta` từ URL (server lab) |
| PoC | P03 | `certutil -urlcache` tải file qua URL |
| PoC | P04 | `certutil -decode` ghi vào `C:\Users\Public` |
| Biến thể | V01 | `mshta` với case/spacing bất thường (`MsHtA.eXe`) |
| Biến thể | V02 | `certutil` bị đổi tên thành `cu.exe` |
| Biến thể | V03 | `cmd.exe` đổi tên thành `winword.exe` rồi gọi `certutil` |
| Biến thể | V04 | chuỗi `cmd → powershell → mshta` kèm URL |

### 3.2. Chạy thu dữ liệu
```powershell
# Trên HOST: bật server lab (phục vụ P02, P03, V04)
cd C:\D05_srv
python -m http.server 8000 --bind 192.168.153.1

# Trong VM:
cd C:\D05_Lab\scripts
Set-ExecutionPolicy -Scope Process Bypass -Force
.\runner.ps1 -Repeat 20 -Batch "batch1"
```
Lặp lại cho `batch2`, `batch3` (revert về `S2_SCRIPTS_READY` giữa mỗi batch). Sau mỗi batch, **export log ra host trước khi revert**:
```powershell
$ev = Get-WinEvent -FilterHashtable @{LogName='Microsoft-Windows-Sysmon/Operational'; Id=1,3,11,22}
$ev | ForEach-Object {
  $x = [xml]$_.ToXml(); $h=@{EventId=$_.Id; Time=$_.TimeCreated.ToUniversalTime().ToString("o")}
  $x.Event.EventData.Data | ForEach-Object { $h[$_.Name]=$_.'#text' }
  $h | ConvertTo-Json -Compress
} | Out-File C:\D05_Lab\out\sysmon_batchN.jsonl -Encoding utf8
Copy-Item C:\D05_Lab\logs\ground_truth.csv C:\D05_Lab\out\ground_truth_batchN.csv
```

### 3.3. Lưu ý quan trọng: P03/V02/V03 bị Windows Defender chặn
Ba scenario dùng `certutil -urlcache` bị Defender phát hiện và xoá (**Trojan:Win32/Ceprolad.A**) **trước khi Sysmon kịp ghi ProcessCreate** — không phải lỗi script. Khắc phục bằng cách tắt Defender rồi chạy lại riêng 3 scenario này (`runner_fix.ps1`, batch4):
```powershell
Set-MpPreference -DisableRealtimeMonitoring $true
Set-MpPreference -DisableBehaviorMonitoring $true
.\runner_fix.ps1 -Repeat 20 -Batch "batch4"
```

## 4. Gán nhãn và tạo dataset (trên HOST)
```powershell
pip install pandas scikit-learn joblib
cd D:\HK5_2026\NT230\Project\scripts
python parse_label.py --data-dir "D:/HK5_2026/NT230/Project/D05_data" --out dataset.csv
```
Kết quả: `dataset.csv`, 664 dòng, 13 scenario + BG, đã trích đặc trưng (binary/path/parent/command-line).

## 5. Chạy detector 3 lớp (trên HOST)

**Lớp 1 — Rule-based:**
```powershell
python detector_rule.py --dataset dataset.csv --out rule_predictions.csv
```

**Lớp 2 — ML (RandomForest, chia theo scenario_id để tránh rò rỉ):**
```powershell
python train.py --dataset dataset.csv --test-frac 0.3 --seed 42 --model-out model.joblib --out ml_predictions.csv
```

**Lớp 3 — Chain/Graph correlation** (phải đặt cùng thư mục với `parse_label.py`):
```powershell
python correlate.py --data-dir "D:/HK5_2026/NT230/Project/D05_data" --window-seconds 30 --out chain_predictions.csv
```

**Tổng hợp & so sánh:**
```powershell
python evaluate.py --rule-predictions rule_predictions.csv --chain-predictions chain_predictions.csv --ml-predictions ml_predictions.csv --out comparison_report.csv
```

> Lưu ý encoding: console Windows mặc định `cp1252`, không in được tiếng Việt có dấu. Dùng `$env:PYTHONUTF8="1"` trước khi chạy, và `>` thay vì `| Out-File` khi lưu kết quả ra file.

## 6. Kết quả

| Lớp | Phạm vi | TP | FP | FN | TN | Precision | Recall | F1 | FPR |
|---|---|---|---|---|---|---|---|---|---|
| Lớp 1 (Rule) | toàn bộ 664 dòng | 360 | 0 | 0 | 304 | 1.000 | 1.000 | 1.000 | 0.000 |
| Lớp 2 (ML) | 144 dòng (scenario chưa thấy lúc train) | 80 | 0 | 0 | 64 | 1.000 | 1.000 | 1.000 | 0.000 |
| Lớp 3 (Chain) | toàn bộ 664 dòng | 360 | 0 | 0 | 304 | 1.000 | 1.000 | 1.000 | 0.000 |
| Ensemble (OR / đa số) | tập công bằng 144 dòng | 80 | 0 | 0 | 64 | 1.000 | 1.000 | 1.000 | 0.000 |

Xem `KET_QUA_CHI_TIET.md` để biết quá trình sửa lỗi dẫn tới kết quả này (ban đầu Lớp 1 và Lớp 3 có false positive đáng kể trước khi được khắc phục).

## 7. An toàn
Xem `SAFETY_CHECKLIST.md`. Tóm tắt: chạy hoàn toàn trong VM cô lập (Host-only, không gateway), không payload thật (marker chỉ ghi file text vô hại), không persistence/exfiltration/credential theft, có snapshot/rollback giữa mỗi đợt thu dữ liệu.
