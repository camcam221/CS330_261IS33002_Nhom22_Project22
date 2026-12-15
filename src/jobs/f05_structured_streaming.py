"""
F05 - Spark Structured Streaming Near Real-Time Analytics (CS330 Đề tài 22).

Tính năng bắt buộc:
- Đếm số click (tổng + view/cart/purchase) trong cửa sổ 5 phút theo event_time (UTC).
- Có .withWatermark("event_ts", ...) để xử lý ~2% dữ liệu đến muộn (late events) và thu thập số bản ghi bị drop.
- Khử trùng event_id có giới hạn state (.dropDuplicates(["event_id", "event_ts"])).
- Có option("checkpointLocation", ...) để khi khởi động lại không nhân đôi số liệu ở sink.
- Dùng foreachBatch idempotent cập nhật nguyên tử bảng Parquet serving/f05_stream_clicks_5m
  và lưu log lastProgress phục vụ đo throughput, p95 latency, backlog và dropped records.
"""

import argparse
import json
import os
import shutil
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp file script
_PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from pyspark.sql import DataFrame, SparkSession
from pyspark.sql import functions as F

from src.common.config_loader import (
    PROJECT_ROOT,
    load_config,
    resolve_execution_mode,
    resolve_storage_paths,
)
from src.common.schemas import CLICK_RAW_SCHEMA
from src.common.spark_session import create_spark_session
from src.jobs.f01_ingest_clean import _parse_utc_ts


def build_streaming_click_aggregation(
    df_raw_stream: DataFrame,
    valid_event_types: List[str],
    valid_channels: List[str],
    watermark_delay: str = "10 minutes",
    window_duration: str = "5 minutes",
) -> DataFrame:
    """
    Hàm thuần xây dựng luồng biến đổi Structured Streaming:
    lọc hợp lệ -> parse event_ts -> withWatermark -> dropDuplicates -> window 5 phút theo channel.
    """
    df_valid = (
        df_raw_stream.withColumn("event_ts", _parse_utc_ts("event_time"))
        .withColumn("ingest_ts", _parse_utc_ts("ingest_time"))
        .filter(
            F.col("event_id").isNotNull()
            & (F.trim(F.col("event_id")) != "")
            & F.col("product_id").isNotNull()
            & (F.trim(F.col("product_id")) != "")
            & F.col("event_ts").isNotNull()
            & F.col("event_type").isin(valid_event_types)
            & F.col("channel").isin(valid_channels)
        )
    )

    # Quan trọng về thứ tự xử lý Stream có State:
    # 1. withWatermark cho phép giữ state trong khoảng watermark_delay (10 phút) để đón 2% sự kiện đến muộn,
    #    đồng thời tự động giải phóng RAM cho các cửa sổ cũ hơn (max(event_ts) - watermark_delay).
    # 2. dropDuplicates kết hợp cột event_ts để Spark giới hạn state khử trùng theo thời gian, tránh OOM.
    # 3. Cửa sổ 5 phút cố định theo event_time (thời điểm phát sinh hành vi thật), hiển thị kèm cột giờ Việt Nam (UTC+7).
    df_agg = (
        df_valid.withWatermark("event_ts", watermark_delay)
        .dropDuplicates(["event_id", "event_ts"])
        .groupBy(F.window(F.col("event_ts"), window_duration).alias("win"), F.col("channel"))
        .agg(
            F.count("*").alias("click_count"),
            F.sum(F.when(F.col("event_type") == "view", 1).otherwise(0)).alias("view_count"),
            F.sum(F.when(F.col("event_type") == "cart", 1).otherwise(0)).alias("cart_count"),
            F.sum(F.when(F.col("event_type") == "purchase", 1).otherwise(0)).alias("purchase_count"),
        )
        .select(
            F.col("win.start").alias("window_start_utc"),
            F.col("win.end").alias("window_end_utc"),
            F.from_utc_timestamp(F.col("win.start"), "Asia/Ho_Chi_Minh").alias("window_start_vn"),
            F.from_utc_timestamp(F.col("win.end"), "Asia/Ho_Chi_Minh").alias("window_end_vn"),
            F.col("channel"),
            F.col("click_count"),
            F.col("view_count"),
            F.col("cart_count"),
            F.col("purchase_count"),
        )
    )
    return df_agg


def _make_idempotent_parquet_sink(
    spark: SparkSession,
    output_parquet_uri: str,
    progress_state: Dict[str, Any],
):
    """
    Tạo hàm foreachBatch cho outputMode('update'):
    Hợp nhất các cửa sổ vừa cập nhật trong batch hiện tại vào bảng trạng thái tích lũy
    theo khóa (window_start_utc, window_end_utc, channel) và ghi nguyên tử ra Serving Parquet.
    Nhờ ghi theo khóa duy nhất, chạy lại từ checkpoint không bao giờ nhân đôi số liệu.
    """
    state_map: Dict[tuple, dict] = {}
    out_path_str = output_parquet_uri.rstrip("/")

    # Nạp lại trạng thái cũ nếu tiến trình khởi động lại cùng sink (phòng trường hợp restart với checkpoint)
    try:
        hadoop_conf = spark._jsc.hadoopConfiguration()
        jvm_path = spark._jvm.org.apache.hadoop.fs.Path(out_path_str)
        fs = jvm_path.getFileSystem(hadoop_conf)
        if fs.exists(jvm_path):
            existing_rows = spark.read.parquet(out_path_str).collect()
            for r in existing_rows:
                key = (r["window_start_utc"], r["window_end_utc"], r["channel"])
                state_map[key] = r.asDict()
    except Exception:
        pass

    def _write_batch(batch_df: DataFrame, batch_id: int) -> None:
        rows = batch_df.collect()
        if not rows:
            return
        for r in rows:
            d = r.asDict()
            key = (d["window_start_utc"], d["window_end_utc"], d["channel"])
            state_map[key] = d

        progress_state["batches_written"] += 1
        all_rows = list(state_map.values())
        df_out = batch_df.sparkSession.createDataFrame(all_rows, schema=batch_df.schema)
        # Ghi đè nguyên tử bảng Serving hiện tại để Dashboard đọc luôn nhất quán
        df_out.coalesce(1).write.mode("overwrite").parquet(out_path_str)

    return _write_batch


def run_streaming_job(
    spark: SparkSession,
    source_type: str,
    stream_input_dir: Path,
    serving_uri: str,
    checkpoint_uri: str,
    cfg: Dict[str, Any],
    watermark_delay: str = "10 minutes",
    window_duration: str = "5 minutes",
    trigger_sec: float = 2.0,
    max_idle_sec: float = 10.0,
    max_files_per_trigger: int = 8,
    continuous: bool = False,
    progress_log_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Khởi chạy Spark Structured Streaming, theo dõi lastProgress và trả về thống kê benchmark."""
    rules = cfg["domain_rules"]

    if source_type == "file":
        stream_input_dir.mkdir(parents=True, exist_ok=True)
        df_raw = (
            spark.readStream.schema(CLICK_RAW_SCHEMA)
            .option("maxFilesPerTrigger", max_files_per_trigger)
            .json(str(stream_input_dir.resolve()).replace("\\", "/"))
        )
    else:
        bootstrap = os.getenv("KAFKA_BOOTSTRAP_SERVERS", cfg["kafka"]["internal_bootstrap"])
        df_kafka = (
            spark.readStream.format("kafka")
            .option("kafka.bootstrap.servers", bootstrap)
            .option("subscribe", cfg["kafka"]["topic_clicks"])
            .option("startingOffsets", "earliest")
            .option("maxOffsetsPerTrigger", 5000)
            .load()
        )
        df_raw = df_kafka.select(
            F.from_json(F.col("value").cast("string"), CLICK_RAW_SCHEMA).alias("data")
        ).select("data.*")

    df_agg = build_streaming_click_aggregation(
        df_raw,
        valid_event_types=rules["event_types"],
        valid_channels=rules["channels"],
        watermark_delay=watermark_delay,
        window_duration=window_duration,
    )

    out_parquet = f"{serving_uri.rstrip('/')}/f05_stream_clicks_5m"
    ckpt_dir = f"{checkpoint_uri.rstrip('/')}/f05_clicks_5m"
    progress_state = {"batches_written": 0}

    query = (
        df_agg.writeStream.outputMode("update")
        .option("checkpointLocation", ckpt_dir)
        .trigger(processingTime=f"{trigger_sec} seconds")
        .foreachBatch(_make_idempotent_parquet_sink(spark, out_parquet, progress_state))
        .start()
    )

    seen_batch_ids = set()
    progress_records: List[Dict[str, Any]] = []
    last_activity_ts = time.perf_counter()

    def _collect_recent_progress() -> None:
        nonlocal last_activity_ts
        # Dùng recentProgress thay vì lastProgress để không bỏ sót batch có dữ liệu khi có batch nhàn rỗi (0 dòng) chạy kế sau
        for p in query.recentProgress:
            bid = p.get("batchId")
            if bid is None or bid in seen_batch_ids:
                continue
            seen_batch_ids.add(bid)
            num_in = int(p.get("numInputRows", 0))
            if num_in > 0:
                last_activity_ts = time.perf_counter()
            state_ops = p.get("stateOperators") or []
            dropped_wm = sum(int(op.get("numRowsDroppedByWatermark", 0)) for op in state_ops)
            state_rows = sum(int(op.get("numRowsTotal", 0)) for op in state_ops)
            dur_ms = (p.get("durationMs") or {}).get("triggerExecution", 0)
            rec = {
                "batchId": bid,
                "timestamp": p.get("timestamp"),
                "numInputRows": num_in,
                "inputRowsPerSecond": round(float(p.get("inputRowsPerSecond", 0.0)), 2),
                "processedRowsPerSecond": round(float(p.get("processedRowsPerSecond", 0.0)), 2),
                "triggerExecutionMs": int(dur_ms),
                "numRowsDroppedByWatermark": dropped_wm,
                "stateRowsTotal": state_rows,
                "watermark": (p.get("eventTime") or {}).get("watermark"),
            }
            progress_records.append(rec)
            if num_in > 0:
                print(
                    f"  [Stream batch={bid}] in={num_in} rows | "
                    f"proc={rec['processedRowsPerSecond']} ev/s | "
                    f"latency={rec['triggerExecutionMs']} ms | dropped_wm={dropped_wm}"
                )

    try:
        while query.isActive:
            _collect_recent_progress()
            if not continuous and seen_batch_ids and (time.perf_counter() - last_activity_ts) >= max_idle_sec:
                query.processAllAvailable()
                _collect_recent_progress()
                break
            time.sleep(0.5)
    except KeyboardInterrupt:
        pass
    finally:
        _collect_recent_progress()
        if query.isActive:
            query.stop()

    if progress_log_path:
        progress_log_path.parent.mkdir(parents=True, exist_ok=True)
        with progress_log_path.open("w", encoding="utf-8") as pf:
            for r in progress_records:
                pf.write(json.dumps(r, ensure_ascii=False) + "\n")

    # Tính các chỉ số tổng hợp từ các micro-batch có dữ liệu
    active_batches = [r for r in progress_records if r["numInputRows"] > 0]
    latencies = sorted(r["triggerExecutionMs"] for r in active_batches)
    throughputs = [r["processedRowsPerSecond"] for r in active_batches if r["processedRowsPerSecond"] > 0]

    def _p95(vals: List[int]) -> float:
        if not vals:
            return 0.0
        idx = min(len(vals) - 1, int(round(0.95 * (len(vals) - 1))))
        return float(vals[idx])

    total_clicks_in_sink = 0
    window_rows_in_sink = 0
    try:
        df_sink = spark.read.parquet(out_parquet)
        window_rows_in_sink = df_sink.count()
        total_clicks_in_sink = int(df_sink.agg(F.sum("click_count").alias("s")).collect()[0]["s"] or 0)
    except Exception:
        pass

    return {
        "source": source_type,
        "watermark": watermark_delay,
        "window": window_duration,
        "batches_with_data": len(active_batches),
        "total_input_rows": sum(r["numInputRows"] for r in active_batches),
        "total_clicks_in_sink": total_clicks_in_sink,
        "window_rows_in_sink": window_rows_in_sink,
        "avg_processed_eps": round(sum(throughputs) / max(1, len(throughputs)), 2),
        "p95_latency_ms": _p95(latencies),
        "max_latency_ms": max(latencies) if latencies else 0,
        "total_dropped_by_watermark": sum(r["numRowsDroppedByWatermark"] for r in progress_records),
        "progress_records": progress_records,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="F05 - Spark Structured Streaming")
    parser.add_argument("--source", choices=["file", "kafka"], default="file")
    parser.add_argument("--mode", choices=["local", "docker"], default=None)
    parser.add_argument("--stream-dir", type=str, default="data_lake/stream_buffer/input")
    parser.add_argument("--storage-root", type=str, default=None)
    parser.add_argument("--watermark", type=str, default="10 minutes")
    parser.add_argument("--window", type=str, default="5 minutes")
    parser.add_argument("--trigger-sec", type=float, default=2.0)
    parser.add_argument("--max-idle-sec", type=float, default=8.0)
    parser.add_argument("--continuous", action="store_true", help="Chay lien tuc cho den khi Ctrl+C")
    parser.add_argument("--reset-checkpoint", action="store_true", help="Xoa checkpoint cu truoc khi chay moi")
    args = parser.parse_args()

    cfg = load_config()
    active_mode = resolve_execution_mode(args.mode)
    storage_paths = resolve_storage_paths(cfg, mode=active_mode)
    if args.storage_root:
        root_p = Path(args.storage_root)
        if not root_p.is_absolute():
            root_p = PROJECT_ROOT / root_p
        storage_paths = {
            k: str((root_p / folder).resolve()).replace("\\", "/")
            for k, folder in cfg["hdfs"]["layers"].items()
        }

    s_dir = Path(args.stream_dir)
    if not s_dir.is_absolute():
        s_dir = PROJECT_ROOT / s_dir

    if args.reset_checkpoint and active_mode == "local":
        ckpt_local = Path(storage_paths["checkpoints"]) / "f05_clicks_5m"
        sink_local = Path(storage_paths["serving"]) / "f05_stream_clicks_5m"
        if ckpt_local.exists():
            shutil.rmtree(ckpt_local)
        if sink_local.exists():
            shutil.rmtree(sink_local)

    spark, init_sec = create_spark_session(
        "CS330_F05_StructuredStreaming",
        mode=active_mode,
        shuffle_partitions=8,
    )
    try:
        log_path = PROJECT_ROOT / "reports" / "f05_stream_progress.jsonl"
        res = run_streaming_job(
            spark=spark,
            source_type=args.source,
            stream_input_dir=s_dir,
            serving_uri=storage_paths["serving"],
            checkpoint_uri=storage_paths["checkpoints"],
            cfg=cfg,
            watermark_delay=args.watermark,
            window_duration=args.window,
            trigger_sec=args.trigger_sec,
            max_idle_sec=args.max_idle_sec,
            continuous=args.continuous,
            progress_log_path=log_path,
        )
        summary_short = {k: v for k, v in res.items() if k != "progress_records"}
        print("============================================================")
        print(f"F05 STREAMING STOPPED | Init: {init_sec}s | {json.dumps(summary_short, ensure_ascii=False)}")
        print("============================================================")
    finally:
        spark.stop()


if __name__ == "__main__":
    main()
