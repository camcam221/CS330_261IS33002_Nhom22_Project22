"""
Benchmark Runner Toàn diện (Bước 7 - CS330 Đề tài 22):
- Chạy F01-F04 và đối chứng Ground Truth 100% trên cả 3 quy mô S (1M), M (5M), L (10M).
- Đo truy vấn tối ưu Trước vs Sau tối ưu (>= 3 lần/cấu hình, lấy median, tách spark_init vs query_proc):
  + Trước tối ưu: Raw JSON/CSV + SortMergeJoin (tắt Broadcast & AQE).
  + Sau tối ưu: Clean Parquet Partition Pruning (30/90 ngày) + Broadcast Join + AQE.
  + Trường hợp tối ưu KHÔNG hiệu quả: over-repartition(256) + cache cho truy vấn dùng 1 lần.
- Đo Streaming ở 2 tốc độ phát (100 ev/s và 300 ev/s): throughput, p95 latency, backlog, dropped_by_watermark.
- Xuất reports/benchmark_results.json, benchmark_batch_sml.csv, benchmark_streaming.csv, explain_plans.txt.
"""

import argparse
import csv
import json
import os
import platform
import shutil
import statistics
import sys
import threading
import time
from pathlib import Path
from typing import Any, Dict, List

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp file script
_PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from pyspark.sql import SparkSession
from pyspark.sql import functions as F

from generator.generate_data import generate_dataset
from src.common.config_loader import PROJECT_ROOT, load_config
from src.common.schemas import (
    CLICK_RAW_SCHEMA,
    ORDER_ITEM_RAW_SCHEMA,
    PRODUCT_RAW_SCHEMA,
)
from src.common.spark_session import create_spark_session
from src.jobs.f01_ingest_clean import _count_files_and_bytes, run_f01
from src.jobs.f02_f04_analytics import run_f02_f04
from src.jobs.f05_stream_producer import load_sorted_click_events, replay_to_file_stream
from src.jobs.f05_structured_streaming import run_streaming_job


def _get_machine_specs() -> Dict[str, Any]:
    """Thu thập thông số máy thật để ghi minh bạch trong báo cáo benchmark (mô phỏng đơn máy)."""
    ram_gb = None
    try:
        import ctypes

        class MEMORYSTATUSEX(ctypes.Structure):
            _fields_ = [
                ("dwLength", ctypes.c_ulong),
                ("dwMemoryLoad", ctypes.c_ulong),
                ("ullTotalPhys", ctypes.c_ulonglong),
                ("ullAvailPhys", ctypes.c_ulonglong),
                ("ullTotalPageFile", ctypes.c_ulonglong),
                ("ullAvailPageFile", ctypes.c_ulonglong),
                ("ullTotalVirtual", ctypes.c_ulonglong),
                ("ullAvailVirtual", ctypes.c_ulonglong),
                ("sullAvailExtendedVirtual", ctypes.c_ulonglong),
            ]

        stat = MEMORYSTATUSEX()
        stat.dwLength = ctypes.sizeof(MEMORYSTATUSEX)
        ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(stat))
        ram_gb = round(stat.ullTotalPhys / (1024**3), 2)
    except Exception:
        pass

    return {
        "os": f"{platform.system()} {platform.release()}",
        "processor": platform.processor(),
        "logical_cores": os.cpu_count(),
        "ram_gb": ram_gb,
        "python_version": platform.python_version(),
        "execution_note": "Chay mo phong don may (local[*] Spark + Local Data Lake), khong phai cum phan tan da node chiu loi that.",
    }


def _make_storage_paths(root: Path, cfg: Dict[str, Any]) -> Dict[str, str]:
    return {
        k: str((root / folder).resolve()).replace("\\", "/")
        for k, folder in cfg["hdfs"]["layers"].items()
    }


def _run_baseline_query(spark: SparkSession, raw_dir: Path, start_date: str, end_date: str) -> Dict[str, Any]:
    """
    Cấu hình TRƯỚC tối ưu:
    - Đọc trực tiếp Raw JSONL + Raw CSV (không Parquet, không Partition Pruning).
    - Ép SortMergeJoin (disable Broadcast + AQE) trên bảng product & clicks/orders lọc 30 ngày chiến dịch.
    """
    t0 = time.perf_counter()
    raw_s = str(raw_dir.resolve()).replace("\\", "/")
    # Đọc toàn bộ tệp văn bản thô (JSONL/CSV) khiến Spark phải quét đủ 90 ngày rồi mới lọc event_date/order_date
    df_prod = (
        spark.read.schema(PRODUCT_RAW_SCHEMA)
        .option("header", "true")
        .csv(f"{raw_s}/products")
        .select("product_id", "category", "list_price")
    )
    df_clicks = spark.read.schema(CLICK_RAW_SCHEMA).json(f"{raw_s}/clicks")
    df_orders = spark.read.schema(ORDER_ITEM_RAW_SCHEMA).option("header", "true").csv(f"{raw_s}/order_items")

    clicks_flt = (
        df_clicks.withColumn("event_ts", F.to_timestamp(F.col("event_time"), "yyyy-MM-dd'T'HH:mm:ss'Z'"))
        .withColumn("event_date", F.to_date("event_ts"))
        .filter(
            F.col("product_id").isNotNull()
            & F.col("event_type").isin("view", "cart", "purchase")
            & (F.col("event_date") >= start_date)
            & (F.col("event_date") <= end_date)
        )
        .join(df_prod, on="product_id", how="inner")
    )
    click_agg = clicks_flt.groupBy("event_date", "channel", "category").agg(F.count("*").alias("click_cnt"))

    orders_flt = (
        df_orders.withColumn("order_ts", F.to_timestamp(F.col("order_time"), "yyyy-MM-dd'T'HH:mm:ss'Z'"))
        .withColumn("order_date", F.to_date("order_ts"))
        .filter(
            (F.col("status") == "completed")
            & (F.col("order_date") >= start_date)
            & (F.col("order_date") <= end_date)
        )
        .join(df_prod, on="product_id", how="inner")
    )
    rev_agg = orders_flt.groupBy("order_date", "category").agg(
        F.sum(F.col("qty") * F.col("unit_price")).alias("rev")
    )

    n_c = click_agg.count()
    n_r = rev_agg.count()
    proc_sec = round(time.perf_counter() - t0, 4)
    return {"proc_sec": proc_sec, "result_rows": n_c + n_r, "df_explain": clicks_flt}


def _run_optimized_query(spark: SparkSession, clean_dir: Path, start_date: str, end_date: str) -> Dict[str, Any]:
    """
    Cấu hình SAU tối ưu:
    - Đọc Clean Parquet phân vùng theo event_date / order_date -> Partition Pruning (30/90 ngày).
    - Broadcast Join bảng product nhỏ (F.broadcast) + AQE.
    """
    # Cấu hình SAU tối ưu:
    # 1. Partition Pruning: Spark chỉ đọc 30 thư mục ngày (event_date=...) thay vì quét toàn bộ 90 ngày.
    # 2. Định dạng Parquet cột: chỉ nạp đúng các cột truy vấn + giải nén Snappy nhanh.
    # 3. F.broadcast(df_prod): chuyển Join thành BroadcastHashJoin tại executor, bỏ qua bước Shuffle bảng lớn.
    t0 = time.perf_counter()
    clean_s = str(clean_dir.resolve()).replace("\\", "/")
    df_prod = F.broadcast(spark.read.parquet(f"{clean_s}/products").select("product_id", "category", "list_price"))
    df_clicks = spark.read.parquet(f"{clean_s}/clicks").filter(
        (F.col("event_date") >= start_date) & (F.col("event_date") <= end_date)
    )
    df_orders = spark.read.parquet(f"{clean_s}/order_items").filter(
        (F.col("order_date") >= start_date) & (F.col("order_date") <= end_date) & (F.col("status") == "completed")
    )

    # Parquet đã có category sẵn từ F01, nhưng vẫn thực hiện Broadcast Join minh họa pattern Star Schema
    clicks_joined = df_clicks.drop("category", "list_price").join(df_prod, on="product_id", how="inner")
    click_agg = clicks_joined.groupBy("event_date", "channel", "category").agg(F.count("*").alias("click_cnt"))

    orders_joined = df_orders.drop("category").join(df_prod, on="product_id", how="inner")
    rev_agg = orders_joined.groupBy("order_date", "category").agg(
        F.sum(F.col("qty") * F.col("unit_price")).alias("rev")
    )

    n_c = click_agg.count()
    n_r = rev_agg.count()
    proc_sec = round(time.perf_counter() - t0, 4)
    return {"proc_sec": proc_sec, "result_rows": n_c + n_r, "df_explain": clicks_joined}


def _run_ineffective_opt_query(spark: SparkSession, clean_dir: Path, start_date: str, end_date: str) -> Dict[str, Any]:
    """
    Trường hợp tối ưu KHÔNG hiệu quả (Counter-productive):
    - Ép repartition(256) gây shuffle toàn mạng + tạo quá nhiều task nhỏ
      và .cache() cho truy vấn chỉ đọc 1 lần rồi bỏ.
    """
    t0 = time.perf_counter()
    clean_s = str(clean_dir.resolve()).replace("\\", "/")
    df_prod = F.broadcast(spark.read.parquet(f"{clean_s}/products").select("product_id", "category"))
    df_clicks = (
        spark.read.parquet(f"{clean_s}/clicks")
        .filter((F.col("event_date") >= start_date) & (F.col("event_date") <= end_date))
        .repartition(256)
        .cache()
    )
    # Materialize cache 1 lần rồi dùng duy nhất 1 lần
    _ = df_clicks.count()
    click_agg = df_clicks.drop("category").join(df_prod, on="product_id", how="inner").groupBy(
        "event_date", "channel", "category"
    ).agg(F.count("*").alias("click_cnt"))
    n_c = click_agg.count()
    df_clicks.unpersist()
    proc_sec = round(time.perf_counter() - t0, 4)
    return {"proc_sec": proc_sec, "result_rows": n_c}


def benchmark_scale(scale_name: str, cfg: Dict[str, Any], repeats: int = 3) -> Dict[str, Any]:
    """Sinh dữ liệu, chạy F01-F04 và đo Benchmark Trước vs Sau tối ưu (>= repeats lần)."""
    print(f"\n==================== BENCHMARK SCALE {scale_name} ====================")
    scale_dir = PROJECT_ROOT / "data_generated" / f"scale_{scale_name}"
    lake_dir = PROJECT_ROOT / "data_generated" / f"lake_{scale_name}"

    if not (scale_dir / "ground_truth.json").exists():
        print(f"[{scale_name}] Dang sinh du lieu...")
        generate_dataset(
            seed=42,
            n_clicks=int(cfg["scales"][scale_name]["clicks"]),
            start_str="2026-01-01",
            end_str="2026-04-01",
            output_dir=scale_dir,
            batch_size=250000,
            rate=100.0,
            scale_name=scale_name,
        )

    gt = json.loads((scale_dir / "ground_truth.json").read_text(encoding="utf-8"))
    mf = json.loads((scale_dir / "manifest.json").read_text(encoding="utf-8"))
    storage_paths = _make_storage_paths(lake_dir, cfg)

    # Chạy F01 + F02-F04 (sử dụng trực tiếp scale_dir làm raw để tiết kiệm IO copy trùng lặp, hoặc copy với S)
    spark_etl, init_etl = create_spark_session(f"CS330_ETL_{scale_name}", mode="local")
    try:
        f01_res = run_f01(
            spark_etl,
            input_dir=scale_dir,
            storage_paths=storage_paths,
            cfg=cfg,
            stage_to_raw=False,
            ground_truth_path=scale_dir / "ground_truth.json",
        )
        f02_04_res = run_f02_f04(
            spark_etl,
            storage_paths=storage_paths,
            min_view_sessions=100,
            ground_truth_path=scale_dir / "ground_truth.json",
        )
        raw_files, raw_bytes = _count_files_and_bytes(spark_etl, str(scale_dir.resolve()).replace("\\", "/"))
        clean_files, clean_bytes = _count_files_and_bytes(spark_etl, storage_paths["clean"])
        n_clicks_clean = f01_res["clicks"]["clean"]
    finally:
        spark_etl.stop()

    start_d = "2026-02-01"
    end_d = "2026-03-02"  # Cửa sổ chiến dịch 30 ngày trong 90 ngày (Partition Pruning quét 30/90 ngày)
    clean_dir = lake_dir / "clean"

    # 1. Chạy repeats lần Cấu hình TRƯỚC tối ưu (mỗi lần mở Spark mới để tách init_sec & tránh OS/JVM warm bias ẩn)
    # Khởi tạo lại SparkSession mới qua từng vòng lặp (repeats) để tách biệt rạch ròi thời gian Init JVM/Spark
    # với thời gian Query Processing thuần túy và tránh thiên lệch do cache JVM/OS từ vòng trước.
    baseline_runs: List[Dict[str, float]] = []
    baseline_explain = ""
    for i in range(repeats):
        sp, init_s = create_spark_session(
            f"CS330_Bench_Base_{scale_name}_{i}",
            mode="local",
            extra_conf={
                "spark.sql.autoBroadcastJoinThreshold": "-1",
                "spark.sql.adaptive.enabled": "false",
            },
        )
        try:
            r = _run_baseline_query(sp, scale_dir, start_d, end_d)
            if i == 0:
                baseline_explain = r["df_explain"]._jdf.queryExecution().simpleString()
            baseline_runs.append({"init_sec": init_s, "proc_sec": r["proc_sec"]})
            print(f"  [Baseline {scale_name} run {i+1}] init={init_s}s | proc={r['proc_sec']}s")
        finally:
            sp.stop()

    # 2. Chạy repeats lần Cấu hình SAU tối ưu
    opt_runs: List[Dict[str, float]] = []
    opt_explain = ""
    opt_partitions = 0
    for i in range(repeats):
        sp, init_s = create_spark_session(
            f"CS330_Bench_Opt_{scale_name}_{i}",
            mode="local",
            extra_conf={"spark.sql.adaptive.enabled": "true"},
        )
        try:
            r = _run_optimized_query(sp, clean_dir, start_d, end_d)
            if i == 0:
                opt_partitions = r["df_explain"].rdd.getNumPartitions()
                opt_explain = r["df_explain"]._jdf.queryExecution().simpleString()
            opt_runs.append({"init_sec": init_s, "proc_sec": r["proc_sec"]})
            print(f"  [Optimized {scale_name} run {i+1}] init={init_s}s | proc={r['proc_sec']}s")
        finally:
            sp.stop()

    # 3. Chạy trường hợp tối ưu KHÔNG hiệu quả (trên quy mô S để minh họa rõ ràng)
    ineff_result = None
    if scale_name == "S":
        ineff_runs = []
        for i in range(repeats):
            sp, init_s = create_spark_session(f"CS330_Bench_Ineff_{scale_name}_{i}", mode="local")
            try:
                r = _run_ineffective_opt_query(sp, clean_dir, start_d, end_d)
                ineff_runs.append({"init_sec": init_s, "proc_sec": r["proc_sec"]})
                print(f"  [Ineffective {scale_name} run {i+1}] init={init_s}s | proc={r['proc_sec']}s")
            finally:
                sp.stop()
        med_ineff = round(statistics.median([x["proc_sec"] for x in ineff_runs]), 4)
        ineff_result = {
            "runs": ineff_runs,
            "median_proc_sec": med_ineff,
            "median_init_sec": round(statistics.median([x["init_sec"] for x in ineff_runs]), 4),
            "partitions": 256,
        }

    med_base_proc = round(statistics.median([x["proc_sec"] for x in baseline_runs]), 4)
    med_base_init = round(statistics.median([x["init_sec"] for x in baseline_runs]), 4)
    med_opt_proc = round(statistics.median([x["proc_sec"] for x in opt_runs]), 4)
    med_opt_init = round(statistics.median([x["init_sec"] for x in opt_runs]), 4)

    total_clicks = int(gt["clicks"]["total_raw"])
    speedup = round(med_base_proc / max(0.001, med_opt_proc), 2)

    return {
        "scale": scale_name,
        "clicks_total": total_clicks,
        "clicks_clean": n_clicks_clean,
        "order_items_total": int(gt["order_items"]["total_raw"]),
        "net_revenue_completed": gt["net_revenue"]["completed_total"],
        "storage": {
            "raw_mb": round(raw_bytes / (1024**2), 3),
            "raw_gb": round(raw_bytes / (1024**3), 4),
            "raw_files": raw_files,
            "clean_parquet_mb": round(clean_bytes / (1024**2), 3),
            "clean_parquet_gb": round(clean_bytes / (1024**3), 4),
            "clean_parquet_files": clean_files,
            "compression_ratio": round(raw_bytes / max(1, clean_bytes), 2),
        },
        "etl_f01_proc_sec": f01_res["duration_sec"],
        "etl_f02_04_proc_sec": f02_04_res["duration_sec"],
        "f01_gt_match": f01_res["ground_truth_match"],
        "f02_04_gt_match": f02_04_res["ground_truth_match"],
        "baseline": {
            "runs": baseline_runs,
            "median_init_sec": med_base_init,
            "median_proc_sec": med_base_proc,
            "throughput_records_per_sec": round(total_clicks / max(0.001, med_base_proc), 1),
            "explain_summary": baseline_explain,
        },
        "optimized": {
            "runs": opt_runs,
            "median_init_sec": med_opt_init,
            "median_proc_sec": med_opt_proc,
            "throughput_records_per_sec": round(total_clicks / max(0.001, med_opt_proc), 1),
            "partitions": opt_partitions,
            "explain_summary": opt_explain,
        },
        "ineffective_optimization": ineff_result,
        "speedup_x": speedup,
    }


def benchmark_streaming(cfg: Dict[str, Any]) -> List[Dict[str, Any]]:
    """Đo benchmark Spark Structured Streaming ở 2 tốc độ phát: 100 ev/s và 300 ev/s."""
    scale_s_dir = PROJECT_ROOT / "data_generated" / "scale_S"
    results = []

    for rate_eps, max_events in [(100.0, 3000), (300.0, 6000)]:
        print(f"\n==================== STREAM BENCHMARK ({rate_eps} ev/s) ====================")
        bench_root = PROJECT_ROOT / "data_generated" / f"stream_bench_{int(rate_eps)}"
        if bench_root.exists():
            shutil.rmtree(bench_root)
        stream_buf = bench_root / "stream_buffer"
        serving_dir = bench_root / "serving"
        ckpt_dir = bench_root / "checkpoints"

        records = load_sorted_click_events(scale_s_dir, max_events=max_events)
        spark, init_sec = create_spark_session(
            f"CS330_StreamBench_{int(rate_eps)}",
            mode="local",
            shuffle_partitions=8,
        )
        try:
            prod_out = {}

            def _run_prod():
                time.sleep(2.5)  # Cho consumer sẵn sàng trước khi phát file đầu tiên
                prod_out["res"] = replay_to_file_stream(
                    records=records,
                    stream_dir=stream_buf,
                    rate=rate_eps,
                    tick_sec=0.5,
                    reset=True,
                )

            t_prod = threading.Thread(target=_run_prod, daemon=True)
            t_prod.start()

            cons_res = run_streaming_job(
                spark=spark,
                source_type="file",
                stream_input_dir=stream_buf / "input",
                serving_uri=str(serving_dir),
                checkpoint_uri=str(ckpt_dir),
                cfg=cfg,
                watermark_delay="10 minutes",
                window_duration="5 minutes",
                trigger_sec=4.0,
                max_idle_sec=12.0,
                max_files_per_trigger=25,
            )
            t_prod.join(timeout=120)
            p_res = prod_out.get("res", {})
            max_backlog = max((r["numInputRows"] for r in cons_res["progress_records"]), default=0)

            results.append(
                {
                    "target_rate_eps": rate_eps,
                    "events_sent": p_res.get("events_sent", max_events),
                    "actual_producer_eps": p_res.get("actual_rate_eps", rate_eps),
                    "spark_init_sec": init_sec,
                    "batches_with_data": cons_res["batches_with_data"],
                    "total_input_rows": cons_res["total_input_rows"],
                    "total_clicks_in_sink": cons_res["total_clicks_in_sink"],
                    "avg_processed_eps": cons_res["avg_processed_eps"],
                    "p95_latency_ms": cons_res["p95_latency_ms"],
                    "max_latency_ms": cons_res["max_latency_ms"],
                    "max_microbatch_backlog_rows": max_backlog,
                    "dropped_by_watermark": cons_res["total_dropped_by_watermark"],
                }
            )
        finally:
            spark.stop()

    return results


def sync_scale_s_to_main_datalake(cfg: Dict[str, Any]) -> None:
    """Đồng bộ kết quả clean/quarantine/serving của mức S và F05 streaming vào data_lake/ chính cho Dashboard."""
    lake_s_dir = PROJECT_ROOT / "data_generated" / "lake_S"
    main_lake = PROJECT_ROOT / cfg["local_fallback"]["base_path"]
    for sub in ["clean", "quarantine", "serving"]:
        src = lake_s_dir / sub
        dst = main_lake / sub
        if src.exists():
            if dst.exists():
                shutil.rmtree(dst)
            shutil.copytree(src, dst)

    # Copy kết quả streaming 100 ev/s vào data_lake/serving/f05_stream_clicks_5m để Dashboard Tab 4 có sẵn số liệu
    src_stream = PROJECT_ROOT / "data_generated" / "stream_bench_100" / "serving" / "f05_stream_clicks_5m"
    dst_stream = main_lake / "serving" / "f05_stream_clicks_5m"
    if src_stream.exists():
        if dst_stream.exists():
            shutil.rmtree(dst_stream)
        shutil.copytree(src_stream, dst_stream)


def main() -> None:
    parser = argparse.ArgumentParser(description="Chay Benchmark S/M/L & Streaming CS330")
    parser.add_argument("--scales", nargs="+", default=["S", "M", "L"], choices=["S", "M", "L"])
    parser.add_argument("--repeats", type=int, default=3)
    parser.add_argument("--skip-stream", action="store_true")
    parser.add_argument("--only-stream", action="store_true")
    args = parser.parse_args()

    cfg = load_config()
    reports_dir = PROJECT_ROOT / "reports"
    reports_dir.mkdir(parents=True, exist_ok=True)
    res_json_path = reports_dir / "benchmark_results.json"

    if args.only_stream and res_json_path.exists():
        existing = json.loads(res_json_path.read_text(encoding="utf-8"))
        batch_results = existing["batch_benchmarks"]
        explain_lines = None
    else:
        batch_results = []
        explain_lines = []
        for sc in args.scales:
            res = benchmark_scale(sc, cfg, repeats=args.repeats)
            batch_results.append(res)
            explain_lines.append(f"=== SCALE {sc} BASELINE (Raw JSON/CSV + SortMergeJoin) ===\n{res['baseline']['explain_summary']}\n")
            explain_lines.append(f"=== SCALE {sc} OPTIMIZED (Parquet Partition Pruning + Broadcast Join) ===\n{res['optimized']['explain_summary']}\n")

    stream_results = [] if args.skip_stream else benchmark_streaming(cfg)
    sync_scale_s_to_main_datalake(cfg)

    full_report = {
        "machine_specs": _get_machine_specs(),
        "repeats_per_config": args.repeats,
        "batch_benchmarks": batch_results,
        "stream_benchmarks": stream_results,
    }
    res_json_path.write_text(
        json.dumps(full_report, indent=2, ensure_ascii=False), encoding="utf-8"
    )
    if explain_lines is not None:
        (reports_dir / "explain_plans.txt").write_text("\n".join(explain_lines), encoding="utf-8")

    # Xuất CSV bảng tổng hợp
    with (reports_dir / "benchmark_batch_sml.csv").open("w", encoding="utf-8", newline="") as f:
        w = csv.writer(f)
        w.writerow(
            [
                "scale",
                "clicks_total",
                "order_items_total",
                "raw_mb",
                "clean_parquet_mb",
                "raw_files",
                "clean_files",
                "base_init_s",
                "base_proc_s",
                "base_rps",
                "opt_init_s",
                "opt_proc_s",
                "opt_rps",
                "speedup_x",
            ]
        )
        for b in batch_results:
            w.writerow(
                [
                    b["scale"],
                    b["clicks_total"],
                    b["order_items_total"],
                    b["storage"]["raw_mb"],
                    b["storage"]["clean_parquet_mb"],
                    b["storage"]["raw_files"],
                    b["storage"]["clean_parquet_files"],
                    b["baseline"]["median_init_sec"],
                    b["baseline"]["median_proc_sec"],
                    b["baseline"]["throughput_records_per_sec"],
                    b["optimized"]["median_init_sec"],
                    b["optimized"]["median_proc_sec"],
                    b["optimized"]["throughput_records_per_sec"],
                    b["speedup_x"],
                ]
            )

    if stream_results:
        with (reports_dir / "benchmark_streaming.csv").open("w", encoding="utf-8", newline="") as f:
            w = csv.DictWriter(f, fieldnames=list(stream_results[0].keys()))
            w.writeheader()
            w.writerows(stream_results)

    print("\n============================================================")
    print("BENCHMARK COMPLETED -> Saved to reports/benchmark_results.json")
    print("============================================================")


if __name__ == "__main__":
    main()
