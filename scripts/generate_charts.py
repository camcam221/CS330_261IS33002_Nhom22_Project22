"""
Sinh toàn bộ 6 Đồ thị thực nghiệm 300 DPI (Đồ thị 4.1 - 4.6)
từ dữ liệu đo thật trong reports/benchmark_results.json và data_lake/serving/.
(Các sơ đồ kiến trúc, Use Case, ERD, Activity được vẽ bằng Draw.io qua scripts/build_drawio_diagrams.py).
"""

import json
import sys
from pathlib import Path

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp `python scripts/generate_charts.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

from src.common.config_loader import PROJECT_ROOT

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.edgecolor"] = "#334155"
plt.rcParams["axes.linewidth"] = 0.8


def draw_benchmark_charts(bench_path: Path, fig_dir: Path) -> None:
    data = json.loads(bench_path.read_text(encoding="utf-8"))
    batches = data["batch_benchmarks"]
    scales = [b["scale"] for b in batches]
    base_proc = [b["baseline"]["median_proc_sec"] for b in batches]
    opt_proc = [b["optimized"]["median_proc_sec"] for b in batches]
    speedups = [b["speedup_x"] for b in batches]
    raw_mb = [b["storage"]["raw_mb"] for b in batches]
    clean_mb = [b["storage"]["clean_parquet_mb"] for b in batches]

    # Đồ thị 4.1: Median Runtime Trước vs Sau tối ưu ở S / M / L
    x = np.arange(len(scales))
    w = 0.35
    fig, ax = plt.subplots(figsize=(8.2, 4.6), dpi=300)
    b1 = ax.bar(x - w / 2, base_proc, w, label="Trước tối ưu (Raw JSON/CSV + SortMergeJoin)", color="#DC2626", alpha=0.88)
    b2 = ax.bar(x + w / 2, opt_proc, w, label="Sau tối ưu (Parquet Pruning + Broadcast Join)", color="#16A34A", alpha=0.88)
    ax.set_xticks(x)
    ax.set_xticklabels([f"Mức {s}\n({b['clicks_total']:,} clicks)" for s, b in zip(scales, batches)], fontsize=9.5)
    ax.set_ylabel("Median Query Processing Time (giây)", fontsize=10)
    ax.set_ylim(0, max(base_proc) * 1.16)
    ax.set_title("Hiệu năng Truy vấn Batch Trước vs Sau tối ưu trên S / M / L (Median 3 lần chạy)", fontsize=11, fontweight="bold")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.legend(fontsize=8.8)
    for rect in b1:
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 0.3, f"{rect.get_height():.2f}s", ha="center", va="bottom", fontsize=8.5)
    for rect, sp in zip(b2, speedups):
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 0.3, f"{rect.get_height():.2f}s\n({sp}x)", ha="center", va="bottom", fontsize=8.5, color="#15803D", fontweight="bold")
    fig.tight_layout()
    fig.savefig(fig_dir / "chart_4_1_batch_sml_runtime.png", dpi=300)
    plt.close(fig)

    # Đồ thị 4.2: Dung lượng lưu trữ Raw vs Clean Parquet
    fig, ax = plt.subplots(figsize=(8.0, 4.4), dpi=300)
    r1 = ax.bar(x - w / 2, raw_mb, w, label="Raw JSONL + CSV", color="#F59E0B")
    r2 = ax.bar(x + w / 2, clean_mb, w, label="Clean Parquet (Snappy)", color="#2563EB")
    ax.set_xticks(x)
    ax.set_xticklabels([f"Mức {s}" for s in scales], fontsize=10)
    ax.set_ylabel("Dung lượng lưu trữ (MB)", fontsize=10)
    ax.set_ylim(0, max(raw_mb) * 1.15)
    ax.set_title("So sánh Dung lượng Raw (JSON/CSV) vs Clean (Parquet Snappy) theo Quy mô", fontsize=11, fontweight="bold")
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.legend()
    for rect in list(r1) + list(r2):
        ax.text(rect.get_x() + rect.get_width() / 2, rect.get_height() + 15, f"{rect.get_height():.1f} MB", ha="center", va="bottom", fontsize=8.5)
    fig.tight_layout()
    fig.savefig(fig_dir / "chart_4_2_storage_compression.png", dpi=300)
    plt.close(fig)

    # Đồ thị 4.3: Trường hợp tối ưu KHÔNG hiệu quả trên mức S
    s_data = next((b for b in batches if b["scale"] == "S"), batches[0])
    if s_data.get("ineffective_optimization"):
        labels = [
            "Sau tối ưu chuẩn\n(Parquet Pruning + Broadcast)",
            "Tối ưu phản tác dụng\n(repartition(256) + single-use cache)",
            "Baseline thô\n(Raw JSON/CSV + SortMergeJoin)",
        ]
        vals = [
            s_data["optimized"]["median_proc_sec"],
            s_data["ineffective_optimization"]["median_proc_sec"],
            s_data["baseline"]["median_proc_sec"],
        ]
        colors = ["#16A34A", "#EA580C", "#DC2626"]
        fig, ax = plt.subplots(figsize=(8.2, 4.2), dpi=300)
        bars = ax.barh(labels, vals, color=colors, height=0.52)
        ax.set_xlabel("Median Query Processing Time (giây)", fontsize=10)
        ax.set_xlim(0, max(vals) * 1.18)
        ax.set_title("Minh họa Trường hợp Tối ưu Không Hiệu quả ở Mức S (1.000.000 clicks)", fontsize=11, fontweight="bold")
        ax.grid(axis="x", linestyle="--", alpha=0.4)
        for bar in bars:
            ax.text(bar.get_width() + 0.15, bar.get_y() + bar.get_height() / 2, f"{bar.get_width():.3f}s", va="center", fontsize=9, fontweight="bold")
        fig.tight_layout()
        fig.savefig(fig_dir / "chart_4_3_ineffective_opt.png", dpi=300)
        plt.close(fig)

    # Đồ thị 4.6: Streaming Benchmark 100 ev/s vs 300 ev/s
    streams = data.get("stream_benchmarks", [])
    if streams:
        rates = [f"{int(s['target_rate_eps'])} ev/s" for s in streams]
        proc_eps = [s["avg_processed_eps"] for s in streams]
        p95_ms = [s["p95_latency_ms"] for s in streams]

        fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.6, 4.2), dpi=300)
        b_tp = ax1.bar(rates, proc_eps, color=["#0284C7", "#7C3AED"], width=0.48)
        ax1.set_title("Throughput xử lý TB (processedRowsPerSecond)", fontsize=10, fontweight="bold")
        ax1.set_ylabel("Events / giây")
        ax1.set_ylim(0, max(proc_eps) * 1.18)
        ax1.grid(axis="y", linestyle="--", alpha=0.4)
        for b in b_tp:
            ax1.text(b.get_x() + b.get_width() / 2, b.get_height() + 5, f"{b.get_height():.1f} ev/s", ha="center", fontsize=9)

        b_lat = ax2.bar(rates, p95_ms, color=["#0D9488", "#E11D48"], width=0.48)
        ax2.set_title("Độ trễ micro-batch p95 (triggerExecution)", fontsize=10, fontweight="bold")
        ax2.set_ylabel("p95 Latency (ms)")
        ax2.set_ylim(0, max(p95_ms) * 1.18)
        ax2.grid(axis="y", linestyle="--", alpha=0.4)
        for b in b_lat:
            ax2.text(b.get_x() + b.get_width() / 2, b.get_height() + 15, f"{b.get_height():.0f} ms", ha="center", fontsize=9)

        fig.suptitle("Hiệu năng Spark Structured Streaming theo Tốc độ phát đầu vào", fontsize=11.5, fontweight="bold")
        fig.tight_layout()
        fig.savefig(fig_dir / "chart_4_6_stream_benchmark.png", dpi=300)
        plt.close(fig)


def draw_business_charts(serving_dir: Path, fig_dir: Path) -> None:
    """Đồ thị 4.4 (Funnel theo kênh) & Đồ thị 4.5 (Doanh thu 90 ngày + Sale spike) từ data_lake/serving."""
    f02_ch = pd.read_parquet(serving_dir / "f02_funnel_by_channel").sort_values("overall_conversion_rate", ascending=True)
    fig, ax = plt.subplots(figsize=(8.4, 4.4), dpi=300)
    y_pos = np.arange(len(f02_ch))
    h = 0.36
    ax.barh(y_pos + h / 2, f02_ch["view_to_cart_rate"] * 100, h, label="View → Cart (%)", color="#3B82F6")
    ax.barh(y_pos - h / 2, f02_ch["overall_conversion_rate"] * 100, h, label="View → Purchase (%)", color="#10B981")
    ax.set_yticks(y_pos)
    ax.set_yticklabels(f02_ch["channel"], fontsize=9.5)
    ax.set_xlabel("Tỷ lệ chuyển đổi (%)")
    ax.set_xlim(0, max(f02_ch["view_to_cart_rate"].max() * 100, 1) * 1.18)
    ax.set_title("So sánh Tỷ lệ Chuyển đổi Phễu (F02) theo Kênh Quảng cáo (Mức S - 1M clicks)", fontsize=11, fontweight="bold")
    ax.grid(axis="x", linestyle="--", alpha=0.4)
    ax.legend()
    for i, (_, row) in enumerate(f02_ch.iterrows()):
        ax.text(row["view_to_cart_rate"] * 100 + 0.4, i + h / 2, f"{row['view_to_cart_rate']*100:.2f}%", va="center", fontsize=8)
        ax.text(row["overall_conversion_rate"] * 100 + 0.4, i - h / 2, f"{row['overall_conversion_rate']*100:.2f}%", va="center", fontsize=8)
    fig.tight_layout()
    fig.savefig(fig_dir / "chart_4_4_funnel_channels.png", dpi=300)
    plt.close(fig)

    f03 = pd.read_parquet(serving_dir / "f03_net_revenue_daily")
    f03["order_date_vn"] = pd.to_datetime(f03["order_date_vn"])
    f03["net_revenue"] = f03["net_revenue"].astype(float)
    daily = f03.groupby("order_date_vn", as_index=False)["net_revenue"].sum().sort_values("order_date_vn")

    fig, ax = plt.subplots(figsize=(9.5, 4.3), dpi=300)
    ax.plot(daily["order_date_vn"], daily["net_revenue"], color="#1D4ED8", lw=1.8, marker="o", markersize=3)
    ax.fill_between(daily["order_date_vn"], daily["net_revenue"], color="#93C5FD", alpha=0.3)
    ax.set_xlabel("Ngày (Asia/Ho_Chi_Minh)")
    ax.set_ylabel("Doanh thu thuần completed (USD)")
    ax.set_title("Diễn biến Doanh thu thuần 90 ngày (F03) và 3 Đợt Sale tăng vọt (Mức S)", fontsize=11, fontweight="bold")
    ax.grid(True, linestyle="--", alpha=0.4)
    fig.autofmt_xdate()
    fig.tight_layout()
    fig.savefig(fig_dir / "chart_4_5_daily_revenue_salespike.png", dpi=300)
    plt.close(fig)


def main() -> None:
    fig_dir = PROJECT_ROOT / "reports" / "figures"
    fig_dir.mkdir(parents=True, exist_ok=True)
    # Xuất 6 đồ thị thực nghiệm 300 DPI (Sơ đồ kiến trúc & UML được vẽ bằng Draw.io riêng)
    draw_benchmark_charts(PROJECT_ROOT / "reports" / "benchmark_results.json", fig_dir)
    draw_business_charts(PROJECT_ROOT / "data_lake" / "serving", fig_dir)
    print(f"[OK] Da tao 6 do thi thuc nghiem 300 DPI tai {fig_dir}")


if __name__ == "__main__":
    main()
