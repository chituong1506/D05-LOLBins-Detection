"""
generate_diagrams.py — Vẽ lại Hình 3.1 (Kiến trúc hệ thống) và Hình 3.3 (Sơ đồ luồng V04)
chuẩn sắc nét (250 DPI), khắc phục lỗi ngược mũi tên, lỗi chính tả 'Máy hos'
và phản ánh đúng thực nghiệm V04 (0/60 EID 3 trong cửa sổ 30s).
"""
import shutil
from pathlib import Path
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

ROOT = Path(__file__).resolve().parent.parent
FIG_DIR = ROOT / "figures"
FIG_DIR.mkdir(exist_ok=True)

plt.rcParams["font.family"] = "sans-serif"
plt.rcParams["font.sans-serif"] = ["Arial", "DejaVu Sans"]


def draw_box(ax, x, y, w, h, title, body="", fc="#FFFFFF", ec="#222222", lw=1.4, title_size=10.5, body_size=8.8):
    box = FancyBboxPatch(
        (x, y), w, h,
        boxstyle="round,pad=0.02,rounding_size=0.08",
        facecolor=fc, edgecolor=ec, linewidth=lw, zorder=3
    )
    ax.add_patch(box)
    if body:
        ax.text(x + w / 2, y + h * 0.72, title, ha="center", va="center",
                fontsize=title_size, fontweight="bold", color="#111111", zorder=4)
        ax.text(x + w / 2, y + h * 0.34, body, ha="center", va="center",
                fontsize=body_size, color="#222222", linespacing=1.35, zorder=4)
    else:
        ax.text(x + w / 2, y + h / 2, title, ha="center", va="center",
                fontsize=title_size, fontweight="bold", color="#111111", zorder=4)


def draw_arrow(ax, x1, y1, x2, y2, ls="-", lw=1.6, color="#111111"):
    ax.annotate(
        "", xy=(x2, y2), xytext=(x1, y1),
        arrowprops=dict(arrowstyle="-|>,head_length=0.6,head_width=0.35",
                        color=color, lw=lw, linestyle=ls),
        zorder=5
    )


def build_arch_diagram():
    fig, ax = plt.subplots(figsize=(12.2, 8.6), dpi=250)
    ax.set_xlim(0, 12.2)
    ax.set_ylim(0, 8.6)
    ax.axis("off")

    # Container 1: VM Collection
    c1 = FancyBboxPatch((0.25, 5.95), 11.7, 2.35, boxstyle="round,pad=0.02,rounding_size=0.1",
                        facecolor="#F7F7F7", edgecolor="#333333", linewidth=1.6, zorder=1)
    ax.add_patch(c1)
    ax.text(6.1, 8.05, "[1] THU THẬP · Máy ảo Windows 10 cô lập (Host-only) + HTTP Server lab trên máy host",
            ha="center", va="center", fontsize=11.0, fontweight="bold", color="#111111", zorder=2)

    y1, h1 = 6.22, 1.55
    draw_box(ax, 0.50, y1, 2.45, h1, "Scenario Runner",
             "runner.ps1 / runner_fix.ps1\n13 kịch bản tự động + BG\n(Benign / PoC / V01–V04)")
    draw_box(ax, 3.45, y1, 2.25, h1, "LOLBins mục tiêu",
             "mshta.exe (T1218.005)\ncertutil.exe (T1105, T1140)\nT1036.003 / T1059.005")
    draw_box(ax, 6.20, y1, 2.50, h1, "Sysmon Telemetry",
             "EID 1 (2.427) · EID 3 (492)\nEID 11 (1.605) · EID 22 (2.798)\nTổng sau khử trùng: 7.322")
    draw_box(ax, 9.20, y1, 2.50, h1, "Xuất dữ liệu (Export)",
             "sysmon_batch1..4.jsonl\nsysmon_background.jsonl\nground_truth_batch*.csv")

    draw_arrow(ax, 2.97, y1 + h1 / 2, 3.43, y1 + h1 / 2)
    draw_arrow(ax, 5.72, y1 + h1 / 2, 6.18, y1 + h1 / 2)
    draw_arrow(ax, 8.72, y1 + h1 / 2, 9.18, y1 + h1 / 2)

    # Vertical arrow 1 -> 2
    draw_arrow(ax, 6.1, 5.93, 6.1, 5.42, lw=2.0)

    # Container 2: Processing & Layer 1-2 (LEFT TO RIGHT!)
    c2 = FancyBboxPatch((0.25, 3.00), 11.7, 2.40, boxstyle="round,pad=0.02,rounding_size=0.1",
                        facecolor="#F2F2F2", edgecolor="#333333", linewidth=1.6, zorder=1)
    ax.add_patch(c2)
    ax.text(6.1, 5.15, "[2] TIỀN XỬ LÝ & PHÁT HIỆN LỚP 1–2 · Máy host (luồng trái → phải)",
            ha="center", va="center", fontsize=11.0, fontweight="bold", color="#111111", zorder=2)

    y2, h2 = 3.28, 1.58
    draw_box(ax, 0.50, y2, 2.50, h2, "parse_label.py",
             "Gộp & khử trùng lặp JSONL\nGán nhãn theo cửa sổ UTC\nTrích 18 đặc trưng tĩnh")
    draw_box(ax, 3.55, y2, 2.35, h2, "dataset.csv",
             "664 mẫu sau làm sạch\n(304 Benign + 360 Malicious)\n17 CommandLine duy nhất", fc="#EAEAEA")
    draw_box(ax, 6.45, y2 + 0.85, 5.25, 0.73, "Lớp 1 — Luật tĩnh (detector_rule.py)",
             "7 điều kiện độc lập (CommandLine, PE OriginalFileName, Parent)",
             title_size=9.8, body_size=8.0)
    draw_box(ax, 6.45, y2, 5.25, 0.73, "Lớp 2 — Học máy (train.py · RandomForest 200 cây)",
             "Group Split theo scenario_id (seed=42, 20-seed, LOSO 14 folds) + SHAP",
             title_size=10.0, body_size=8.3)

    draw_arrow(ax, 3.02, y2 + h2 / 2, 3.53, y2 + h2 / 2)
    # Branch dataset.csv -> Layer 1 and Layer 2
    draw_arrow(ax, 5.92, y2 + h2 * 0.72, 6.43, y2 + 1.21)
    draw_arrow(ax, 5.92, y2 + h2 * 0.28, 6.43, y2 + 0.36)

    # Vertical arrow 2 -> 3
    draw_arrow(ax, 6.1, 2.98, 6.1, 2.47, lw=2.0)

    # Container 3: Layer 3 & Aggregation (FIXED "Máy host"!)
    c3 = FancyBboxPatch((0.25, 0.25), 11.7, 2.20, boxstyle="round,pad=0.02,rounding_size=0.1",
                        facecolor="#FAFAFA", edgecolor="#333333", linewidth=1.6, zorder=1)
    ax.add_patch(c3)
    ax.text(6.1, 2.20, "[3] LỚP 3 & TỔNG HỢP ĐÁNH GIÁ · Máy host",
            ha="center", va="center", fontsize=11.0, fontweight="bold", color="#111111", zorder=2)

    y3, h3 = 0.50, 1.42
    draw_box(ax, 0.50, y3, 3.55, h3, "Lớp 3 — Chain/Graph (correlate.py)",
             "Dựng cây ProcessGuid + tổ tiên\nTương quan EID 1/3/11 trong 30 giây\nTính chain_score (0–4)")
    draw_box(ax, 4.55, y3, 3.45, h3, "evaluate.py & eval_robustness.py",
             "Tổng hợp Ensemble OR / Đa số (≥2/3)\nKiểm định 20-seed, LOSO (14 folds)\nAblation Study (gồm bỏ \\markers\\)")
    draw_box(ax, 8.50, y3, 3.20, h3, "Báo cáo & Kiểm chứng",
             "Precision · Recall · F1 · FPR\nBiểu đồ SHAP & phân tích lỗi v1→v2\nKiểm thử trực tiếp (demo_live.py)")

    draw_arrow(ax, 4.07, y3 + h3 / 2, 4.53, y3 + h3 / 2)
    draw_arrow(ax, 8.02, y3 + h3 / 2, 8.48, y3 + h3 / 2)

    out_path = FIG_DIR / "Kiến trúc hệ thống.png"
    fig.savefig(out_path, bbox_inches="tight", facecolor="white", pad_inches=0.12)
    plt.close(fig)
    print(f"Đã vẽ lại Hình 3.1: {out_path}")


def build_v04_diagram():
    fig, ax = plt.subplots(figsize=(11.8, 6.8), dpi=250)
    ax.set_xlim(0, 11.8)
    ax.set_ylim(0, 6.8)
    ax.axis("off")

    actors = [
        (1.4, "cmd.exe"),
        (4.4, "powershell.exe"),
        (7.4, "mshta.exe"),
        (10.4, "Server lab (:8000)"),
    ]

    # Top and bottom actor boxes + vertical lifelines
    for cx, name in actors:
        draw_box(ax, cx - 1.05, 6.05, 2.1, 0.55, name, fc="#EDEDED", ec="#222222", lw=1.3, title_size=10.5)
        draw_box(ax, cx - 1.05, 0.20, 2.1, 0.55, name, fc="#EDEDED", ec="#222222", lw=1.3, title_size=10.5)
        ax.plot([cx, cx], [0.75, 6.05], color="#666666", lw=1.2, ls="--", zorder=1)

    # Step 1: cmd -> powershell
    y = 5.45
    draw_arrow(ax, 1.4, y, 4.4, y, lw=1.6)
    ax.text(2.9, y + 0.16, 'powershell -NoProfile -c "mshta http://.../admin_tool.hta"',
            ha="center", va="bottom", fontsize=8.8, color="#111111")
    draw_box(ax, 0.85, 4.82, 4.1, 0.48,
             "Sysmon EID 1 (Thực nghiệm: 60/60) · Parent = cmd.exe",
             fc="#FFFFFF", ec="#222222", lw=1.1, title_size=8.6)

    # Step 2: powershell -> mshta
    y = 4.32
    draw_arrow(ax, 4.4, y, 7.4, y, lw=1.6)
    ax.text(5.9, y + 0.14, "spawn mshta.exe kèm URL từ xa",
            ha="center", va="bottom", fontsize=9.0, color="#111111")
    draw_box(ax, 4.05, 3.55, 4.4, 0.60,
             "Sysmon EID 1 (Thực nghiệm: 60/60)",
             "Parent = powershell.exe · Grandparent = cmd.exe",
             fc="#FFFFFF", ec="#222222", lw=1.1, title_size=8.8, body_size=8.3)

    # Step 3: mshta -> server (DASHED: no EID 3 observed in 30s!)
    y = 2.98
    draw_arrow(ax, 7.4, y, 10.4, y, ls="--", lw=1.4, color="#555555")
    ax.text(8.9, y + 0.12, "HTTP GET /admin_tool.hta (tải nội dung HTA)",
            ha="center", va="bottom", fontsize=8.7, color="#333333")
    note_e3 = FancyBboxPatch((6.85, 2.25), 4.25, 0.56, boxstyle="round,pad=0.02,rounding_size=0.06",
                             facecolor="#F5F5F5", edgecolor="#555555", linewidth=1.2, linestyle="--", zorder=3)
    ax.add_patch(note_e3)
    ax.text(8.975, 2.63, "Sysmon EID 3: KHÔNG ghi nhận trên thực nghiệm (0/60)",
            ha="center", va="center", fontsize=8.4, fontweight="bold", color="#222222", zorder=4)
    ax.text(8.975, 2.40, "(chưa đối chiếu HTTP access log / ảnh hưởng bộ nhớ đệm)",
            ha="center", va="center", fontsize=7.9, style="italic", color="#444444", zorder=4)

    # Return arrow server -> mshta
    draw_arrow(ax, 10.4, 1.98, 7.4, 1.98, ls="--", lw=1.2, color="#555555")
    ax.text(8.9, 2.02, "trả nội dung HTA", ha="center", va="bottom", fontsize=8.3, color="#444444")

    # Step 4: mshta self-action (VBScript -> FileCreate)
    ax.annotate("", xy=(7.4, 1.48), xytext=(7.4, 1.82),
                arrowprops=dict(arrowstyle="-|>,head_length=0.5,head_width=0.3",
                                connectionstyle="arc3,rad=-1.8", color="#111111", lw=1.4), zorder=5)
    ax.text(7.95, 1.65, "Thực thi VBScript (T1059.005)\nghi tệp marker cục bộ",
            ha="left", va="center", fontsize=8.6, color="#111111")
    draw_box(ax, 4.70, 0.86, 5.80, 0.58,
             "Sysmon EID 11 FileCreate (Thực nghiệm: 59/60)",
             "Target: C:\\D05_Lab\\markers\\mshta_marker.txt",
             fc="#FFFFFF", ec="#222222", lw=1.1, title_size=8.6, body_size=8.1)

    out_path = FIG_DIR / "Sơ đồ luồng V04.png"
    fig.savefig(out_path, bbox_inches="tight", facecolor="white", pad_inches=0.12)
    plt.close(fig)
    print(f"Đã vẽ lại Hình 3.3: {out_path}")


def stage_real_lab_screenshots():
    src_dir = Path(r"C:\Users\Admin\.gemini\antigravity\brain\94ca0c70-e265-40b5-a5f7-bd8f983801b4\.user_uploaded")
    pairs = [
        ("media_1796831034171_551e3708.png", FIG_DIR / "lab_vm_v02_sysmon.png"),
        ("media_1796831044139_5f24fb0e.png", FIG_DIR / "lab_host_http_server.png"),
    ]
    for src_name, dst in pairs:
        src = src_dir / src_name
        if src.exists():
            shutil.copy2(src, dst)
            print(f"Đã lưu ảnh thực nghiệm thật: {dst}")
        else:
            print(f"Cảnh báo: không thấy {src}")


if __name__ == "__main__":
    build_arch_diagram()
    build_v04_diagram()
    stage_real_lab_screenshots()
