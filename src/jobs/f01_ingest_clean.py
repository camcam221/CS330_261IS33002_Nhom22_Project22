"""
F01 - Ingestion, Cleaning, Quarantine & Deduplication (CS330 Đề tài 22).

Nhiệm vụ:
1. Đưa dữ liệu nguồn vào tầng Raw (nếu bật --stage-to-raw) và đọc bằng schema tường minh (PERMISSIVE).
2. Kiểm tra null, định dạng timestamp UTC, miền giá trị hợp lệ và khóa ngoại (Broadcast Join bảng product).
3. Phân loại theo định luật loại trừ nhau 100%:
   Tổng đầu vào = Hợp lệ (Clean) + Lỗi (Quarantine) + Trùng (Duplicate)
4. Lưu tầng Clean & Quarantine ở định dạng Parquet nén Snappy (có partitionBy ngày để tối ưu Pruning
   và kiểm soát số file để tránh Small File Problem).
5. Bắt buộc đọc ngược lại từ kho Parquet đã ghi để đối chứng số bản ghi và ghi f01_quality_summary.
"""

import argparse
import json
import sys
import time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp `python src/jobs/f01_ingest_clean.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from pyspark.sql import DataFrame, SparkSession, Window
from pyspark.sql import functions as F

from src.common.config_loader import (
    PROJECT_ROOT,
    load_config,
    resolve_execution_mode,
    resolve_storage_paths,
)
from src.common.schemas import (
    CLICK_RAW_SCHEMA,
    ORDER_ITEM_RAW_SCHEMA,
    PRODUCT_RAW_SCHEMA,
)
from src.common.spark_session import create_spark_session


def _parse_utc_ts(col_name: str) -> F.Column:
    """Chuyển chuỗi thời gian sang TimestampType chuẩn UTC (hỗ trợ ISO-Z hoặc khoảng trắng)."""
    trimmed = F.trim(F.col(col_name))
    # Dùng F.coalesce để thử lần lượt nhiều định dạng ISO-8601 phổ biến; nếu tất cả đều hỏng trả về NULL -> bị bắt sang Quarantine
    return F.coalesce(
        F.to_timestamp(trimmed, "yyyy-MM-dd'T'HH:mm:ss'Z'"),
        F.to_timestamp(trimmed, "yyyy-MM-dd'T'HH:mm:ss.SSS'Z'"),
        F.to_timestamp(trimmed, "yyyy-MM-dd HH:mm:ss"),
    )


def clean_products_df(
    df_raw_products: DataFrame,
    valid_categories: List[str],
) -> Tuple[DataFrame, DataFrame, DataFrame]:
    """Làm sạch bảng product, tách Quarantine và khử trùng theo product_id."""
    df = df_raw_products.withColumn(
        "error_reason",
        F.when(F.col("_corrupt_record").isNotNull(), F.lit("corrupt_record"))
        .when(F.col("product_id").isNull() | (F.trim(F.col("product_id")) == ""), F.lit("missing_product_id"))
        .when(F.col("category").isNull() | (~F.col("category").isin(valid_categories)), F.lit("invalid_category"))
        .when(F.col("list_price").isNull() | (F.col("list_price") <= 0), F.lit("invalid_list_price"))
        .otherwise(F.lit(None).cast("string")),
    )

    df_quarantine = df.filter(F.col("error_reason").isNotNull())
    df_valid = df.filter(F.col("error_reason").isNull()).drop("error_reason", "_corrupt_record")

    w = Window.partitionBy("product_id").orderBy(F.col("category").asc(), F.col("list_price").asc())
    df_ranked = df_valid.withColumn("_rn", F.row_number().over(w))

    df_clean = df_ranked.filter(F.col("_rn") == 1).drop("_rn")
    df_dup = df_ranked.filter(F.col("_rn") > 1).drop("_rn")
    return df_clean, df_quarantine, df_dup


def clean_clicks_df(
    df_raw_clicks: DataFrame,
    df_clean_products: DataFrame,
    valid_event_types: List[str],
    valid_channels: List[str],
    valid_devices: List[str],
) -> Tuple[DataFrame, DataFrame, DataFrame]:
    """
    Làm sạch bảng click:
    1. Parse event_ts, ingest_ts (UTC).
    2. Broadcast join bảng product để kiểm tra khóa ngoại product_id và làm giàu category/list_price.
    3. Tách các dòng có error_reason != null vào Quarantine.
    4. Khử trùng các dòng hợp lệ theo event_id (giữ bản ghi đến sớm nhất).
    """
    # Broadcast Join: bảng product nhỏ (~10.000 dòng, < 1 MB) được sao chép tới mọi Worker/Task
    # giúp kiểm tra khóa ngoại product_id hoàn toàn cục bộ, triệt tiêu Shuffle bảng clicks 10 triệu dòng.
    prod_ref = F.broadcast(
        df_clean_products.select(
            F.col("product_id").alias("_ref_pid"),
            F.col("category").alias("prod_category"),
            F.col("list_price").alias("prod_list_price"),
        )
    )

    df = (
        df_raw_clicks.withColumn("event_ts", _parse_utc_ts("event_time"))
        .withColumn("ingest_ts", _parse_utc_ts("ingest_time"))
        .join(prod_ref, F.col("product_id") == F.col("_ref_pid"), "left")
        .drop("_ref_pid")
    )

    # Thứ tự kiểm tra chất lượng TRƯỚC -> khử trùng SAU nhằm đảm bảo định luật phân loại loại trừ nhau:
    # Tổng đầu vào = Hợp lệ (Clean) + Lỗi (Quarantine) + Trùng (Duplicate)
    df = df.withColumn(
        "error_reason",
        F.when(F.col("_corrupt_record").isNotNull(), F.lit("corrupt_record"))
        .when(F.col("event_id").isNull() | (F.trim(F.col("event_id")) == ""), F.lit("missing_event_id"))
        .when(
            F.col("session_id").isNull()
            | (F.trim(F.col("session_id")) == "")
            | F.col("user_id").isNull()
            | (F.trim(F.col("user_id")) == ""),
            F.lit("missing_session_or_user"),
        )
        .when(F.col("product_id").isNull() | (F.trim(F.col("product_id")) == ""), F.lit("missing_product_id"))
        .when(F.col("event_ts").isNull() | F.col("ingest_ts").isNull(), F.lit("invalid_timestamp"))
        .when(F.col("event_type").isNull() | (~F.col("event_type").isin(valid_event_types)), F.lit("invalid_event_type"))
        .when(F.col("channel").isNull() | (~F.col("channel").isin(valid_channels)), F.lit("invalid_channel"))
        .when(F.col("device").isNull() | (~F.col("device").isin(valid_devices)), F.lit("invalid_device"))
        .when(F.col("prod_category").isNull(), F.lit("unknown_product_id"))
        .otherwise(F.lit(None).cast("string")),
    )

    df_quarantine = df.filter(F.col("error_reason").isNotNull()).drop("prod_category", "prod_list_price")

    df_valid = df.filter(F.col("error_reason").isNull()).drop("error_reason", "_corrupt_record")
    # Wide Transformation (Shuffle theo event_id): đánh số thứ tự theo ingest_ts tăng dần để giữ bản tin đến sớm nhất (rn == 1)
    w = Window.partitionBy("event_id").orderBy(F.col("ingest_ts").asc(), F.col("event_ts").asc())
    df_ranked = df_valid.withColumn("_rn", F.row_number().over(w))

    df_clean = (
        df_ranked.filter(F.col("_rn") == 1)
        .drop("_rn")
        .withColumnRenamed("prod_category", "category")
        .withColumnRenamed("prod_list_price", "list_price")
        # Tạo cột event_date để phân vùng thư mục Parquet (phục vụ Partition Pruning khi truy vấn khoảng ngày)
        .withColumn("event_date", F.to_date(F.col("event_ts")))
        # Tính độ trễ (giây) giữa ingest_time và event_time để gắn cờ dữ liệu đến muộn (is_late > 60s)
        .withColumn("delay_sec", F.unix_timestamp(F.col("ingest_ts")) - F.unix_timestamp(F.col("event_ts")))
        .withColumn("is_late", F.col("delay_sec") > 60)
    )
    df_dup = df_ranked.filter(F.col("_rn") > 1).drop("_rn")
    return df_clean, df_quarantine, df_dup


def clean_order_items_df(
    df_raw_orders: DataFrame,
    df_clean_products: DataFrame,
    valid_statuses: List[str],
) -> Tuple[DataFrame, DataFrame, DataFrame]:
    """
    Làm sạch bảng order_item:
    1. Parse order_ts (UTC).
    2. Broadcast join bảng product để kiểm tra khóa ngoại product_id và gắn category.
    3. Cách ly lỗi (null, qty/unit_price <= 0, status sai, FK sai) vào Quarantine.
    4. Khử trùng theo khóa phức hợp (order_id, line_id).
    """
    prod_ref = F.broadcast(
        df_clean_products.select(
            F.col("product_id").alias("_ref_pid"),
            F.col("category").alias("prod_category"),
        )
    )

    df = (
        df_raw_orders.withColumn("order_ts", _parse_utc_ts("order_time"))
        .join(prod_ref, F.col("product_id") == F.col("_ref_pid"), "left")
        .drop("_ref_pid")
    )

    df = df.withColumn(
        "error_reason",
        F.when(F.col("_corrupt_record").isNotNull(), F.lit("corrupt_record"))
        .when(
            F.col("order_id").isNull() | (F.trim(F.col("order_id")) == "") | F.col("line_id").isNull(),
            F.lit("missing_order_key"),
        )
        .when(
            F.col("session_id").isNull()
            | (F.trim(F.col("session_id")) == "")
            | F.col("user_id").isNull()
            | (F.trim(F.col("user_id")) == ""),
            F.lit("missing_session_or_user"),
        )
        .when(F.col("product_id").isNull() | (F.trim(F.col("product_id")) == ""), F.lit("missing_product_id"))
        .when(F.col("order_ts").isNull(), F.lit("invalid_timestamp"))
        .when(
            F.col("qty").isNull() | (F.col("qty") <= 0) | F.col("unit_price").isNull() | (F.col("unit_price") <= 0),
            F.lit("invalid_qty_or_price"),
        )
        .when(F.col("status").isNull() | (~F.col("status").isin(valid_statuses)), F.lit("invalid_status"))
        .when(F.col("prod_category").isNull(), F.lit("unknown_product_id"))
        .otherwise(F.lit(None).cast("string")),
    )

    df_quarantine = df.filter(F.col("error_reason").isNotNull()).drop("prod_category")

    df_valid = df.filter(F.col("error_reason").isNull()).drop("error_reason", "_corrupt_record")
    w = Window.partitionBy("order_id", "line_id").orderBy(F.col("order_ts").asc())
    df_ranked = df_valid.withColumn("_rn", F.row_number().over(w))

    df_clean = (
        df_ranked.filter(F.col("_rn") == 1)
        .drop("_rn")
        .withColumnRenamed("prod_category", "category")
        .withColumn("order_date", F.to_date(F.col("order_ts")))
    )
    df_dup = df_ranked.filter(F.col("_rn") > 1).drop("_rn")
    return df_clean, df_quarantine, df_dup


def _stage_local_dir_to_storage(spark: SparkSession, local_dir: Path, raw_uri: str) -> None:
    """Đưa toàn bộ file nguồn (products, clicks, order_items) vào tầng RAW trên HDFS hoặc Local Lake."""
    hadoop_conf = spark._jsc.hadoopConfiguration()
    jvm_path = spark._jvm.org.apache.hadoop.fs.Path
    target = jvm_path(raw_uri)
    fs = target.getFileSystem(hadoop_conf)
    if fs.exists(target):
        fs.delete(target, True)
    fs.mkdirs(target)

    for sub in ["products", "clicks", "order_items"]:
        src_sub = local_dir / sub
        if src_sub.exists():
            dst_sub = jvm_path(f"{raw_uri.rstrip('/')}/{sub}")
            fs.copyFromLocalFile(False, True, jvm_path(str(src_sub.resolve())), dst_sub)


def _count_files_and_bytes(spark: SparkSession, uri: str) -> Tuple[int, int]:
    """Đếm số file dữ liệu (bỏ qua _SUCCESS) và tổng dung lượng bytes trên HDFS hoặc Local."""
    hadoop_conf = spark._jsc.hadoopConfiguration()
    jvm_path = spark._jvm.org.apache.hadoop.fs.Path
    target = jvm_path(uri)
    fs = target.getFileSystem(hadoop_conf)
    if not fs.exists(target):
        return 0, 0

    file_count = 0
    total_bytes = 0
    it = fs.listFiles(target, True)
    while it.hasNext():
        st = it.next()
        name = st.getPath().getName()
        if not name.startswith("_") and not name.startswith("."):
            file_count += 1
            total_bytes += int(st.getLen())
    return file_count, total_bytes


def _write_json_to_uri(spark: SparkSession, uri: str, data: Dict[str, Any]) -> None:
    """Ghi dict JSON lên HDFS hoặc ổ đĩa cục bộ thông qua Hadoop FileSystem API."""
    hadoop_conf = spark._jsc.hadoopConfiguration()
    jvm_path = spark._jvm.org.apache.hadoop.fs.Path
    target = jvm_path(uri)
    fs = target.getFileSystem(hadoop_conf)
    if target.getParent() is not None and not fs.exists(target.getParent()):
        fs.mkdirs(target.getParent())
    out_stream = fs.create(target, True)
    try:
        out_stream.write(bytearray(json.dumps(data, indent=2, ensure_ascii=False).encode("utf-8")))
    finally:
        out_stream.close()


def run_f01(
    spark: SparkSession,
    input_dir: Path,
    storage_paths: Dict[str, str],
    cfg: Dict[str, Any],
    stage_to_raw: bool = True,
    ground_truth_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Chạy trọn vẹn pipeline F01: Stage Raw -> Clean/Quarantine/Dup -> Read-back verify -> Summary."""
    t0 = time.perf_counter()
    raw_uri = storage_paths["raw"].rstrip("/")
    clean_uri = storage_paths["clean"].rstrip("/")
    quarantine_uri = storage_paths["quarantine"].rstrip("/")
    serving_uri = storage_paths["serving"].rstrip("/")

    if stage_to_raw:
        _stage_local_dir_to_storage(spark, input_dir, raw_uri)
        source_base = raw_uri
    else:
        source_base = str(input_dir.resolve()).replace("\\", "/")

    rules = cfg["domain_rules"]

    # 1. Đọc dữ liệu nguồn bằng schema tường minh ở chế độ PERMISSIVE
    df_raw_products = (
        spark.read.schema(PRODUCT_RAW_SCHEMA)
        .option("header", "true")
        .option("mode", "PERMISSIVE")
        .option("columnNameOfCorruptRecord", "_corrupt_record")
        .csv(f"{source_base}/products")
    )
    df_raw_clicks = (
        spark.read.schema(CLICK_RAW_SCHEMA)
        .option("mode", "PERMISSIVE")
        .option("columnNameOfCorruptRecord", "_corrupt_record")
        .json(f"{source_base}/clicks")
    )
    df_raw_orders = (
        spark.read.schema(ORDER_ITEM_RAW_SCHEMA)
        .option("header", "true")
        .option("mode", "PERMISSIVE")
        .option("columnNameOfCorruptRecord", "_corrupt_record")
        .csv(f"{source_base}/order_items")
    )

    raw_clicks_count = df_raw_clicks.count()
    raw_orders_count = df_raw_orders.count()
    raw_products_count = df_raw_products.count()

    # 2. Làm sạch, cách ly Quarantine và khử trùng
    df_clean_prod, df_q_prod, df_dup_prod = clean_products_df(df_raw_products, rules["categories"])
    df_clean_prod.cache()

    df_clean_clicks, df_q_clicks, df_dup_clicks = clean_clicks_df(
        df_raw_clicks, df_clean_prod, rules["event_types"], rules["channels"], rules["devices"]
    )
    df_clean_orders, df_q_orders, df_dup_orders = clean_order_items_df(
        df_raw_orders, df_clean_prod, rules["order_statuses"]
    )

    # Đếm số Duplicate trực tiếp trước khi ghi (hoặc có thể lưu bảng duplicate audit nếu cần)
    dup_clicks_count = df_dup_clicks.count()
    dup_orders_count = df_dup_orders.count()
    dup_prod_count = df_dup_prod.count()

    # 3. Ghi Parquet xuống tầng Clean và Quarantine (tránh small file khi ghi phân vùng theo ngày)
    df_clean_prod.coalesce(1).write.mode("overwrite").parquet(f"{clean_uri}/products")
    df_q_prod.coalesce(1).write.mode("overwrite").parquet(f"{quarantine_uri}/products")

    # Repartition theo cột partition để mỗi thư mục ngày chỉ sinh 1 file Parquet (giảm Small File Problem)
    df_clean_clicks.repartition("event_date").write.mode("overwrite").partitionBy("event_date").parquet(
        f"{clean_uri}/clicks"
    )
    df_q_clicks.coalesce(2).write.mode("overwrite").parquet(f"{quarantine_uri}/clicks")

    df_clean_orders.repartition("order_date").write.mode("overwrite").partitionBy("order_date").parquet(
        f"{clean_uri}/order_items"
    )
    df_q_orders.coalesce(1).write.mode("overwrite").parquet(f"{quarantine_uri}/order_items")

    df_clean_prod.unpersist()

    # 4. BẮT BUỘC ĐỌC LẠI TỪ KHO PARQUET ĐÃ GHI ĐỂ ĐỐI CHỨNG
    rb_clicks_clean = spark.read.parquet(f"{clean_uri}/clicks")
    rb_clicks_q = spark.read.parquet(f"{quarantine_uri}/clicks")
    rb_orders_clean = spark.read.parquet(f"{clean_uri}/order_items")
    rb_orders_q = spark.read.parquet(f"{quarantine_uri}/order_items")
    rb_prod_clean = spark.read.parquet(f"{clean_uri}/products")
    rb_prod_q = spark.read.parquet(f"{quarantine_uri}/products")

    clean_clicks_count = rb_clicks_clean.count()
    q_clicks_count = rb_clicks_q.count()
    clean_orders_count = rb_orders_clean.count()
    q_orders_count = rb_orders_q.count()
    clean_prod_count = rb_prod_clean.count()
    q_prod_count = rb_prod_q.count()

    # Kiểm chứng định luật bảo toàn loại trừ nhau 100%
    assert raw_clicks_count == clean_clicks_count + q_clicks_count + dup_clicks_count, (
        f"Click conservation failed: {raw_clicks_count} != {clean_clicks_count} + {q_clicks_count} + {dup_clicks_count}"
    )
    assert raw_orders_count == clean_orders_count + q_orders_count + dup_orders_count, (
        f"Order conservation failed: {raw_orders_count} != {clean_orders_count} + {q_orders_count} + {dup_orders_count}"
    )
    assert raw_products_count == clean_prod_count + q_prod_count + dup_prod_count

    q_clicks_by_reason = {
        r["error_reason"]: int(r["cnt"])
        for r in rb_clicks_q.groupBy("error_reason").count().withColumnRenamed("count", "cnt").collect()
    }
    q_orders_by_reason = {
        r["error_reason"]: int(r["cnt"])
        for r in rb_orders_q.groupBy("error_reason").count().withColumnRenamed("count", "cnt").collect()
    }
    late_clicks_count = rb_clicks_clean.filter(F.col("is_late") == True).count()

    # Đối chứng với ground_truth.json (nếu có)
    gt_file = ground_truth_path or (input_dir / "ground_truth.json")
    gt_match = None
    if gt_file.exists():
        gt = json.loads(gt_file.read_text(encoding="utf-8"))
        gt_match = {
            "clicks_total_match": raw_clicks_count == gt["clicks"]["total_raw"],
            "clicks_clean_match": clean_clicks_count == gt["clicks"]["clean"],
            "clicks_quarantine_match": q_clicks_count == gt["clicks"]["quarantine_total"],
            "clicks_dup_match": dup_clicks_count == gt["clicks"]["duplicate"],
            "clicks_late_gt_60s_match": late_clicks_count == gt["clicks"]["late_events_gt_60s"],
            "orders_total_match": raw_orders_count == gt["order_items"]["total_raw"],
            "orders_clean_match": clean_orders_count == gt["order_items"]["clean"],
            "orders_quarantine_match": q_orders_count == gt["order_items"]["quarantine_total"],
            "orders_dup_match": dup_orders_count == gt["order_items"]["duplicate"],
        }
        assert all(gt_match.values()), f"Ground truth mismatch in F01: {gt_match}"

    raw_files, raw_bytes = _count_files_and_bytes(spark, source_base)
    clean_files, clean_bytes = _count_files_and_bytes(spark, clean_uri)
    q_files, q_bytes = _count_files_and_bytes(spark, quarantine_uri)

    duration_sec = round(time.perf_counter() - t0, 3)
    summary = {
        "duration_sec": duration_sec,
        "products": {"raw": raw_products_count, "clean": clean_prod_count, "quarantine": q_prod_count, "duplicate": dup_prod_count},
        "clicks": {
            "raw": raw_clicks_count,
            "clean": clean_clicks_count,
            "quarantine": q_clicks_count,
            "duplicate": dup_clicks_count,
            "late_gt_60s": late_clicks_count,
            "quarantine_by_reason": q_clicks_by_reason,
            "conservation_ok": True,
        },
        "order_items": {
            "raw": raw_orders_count,
            "clean": clean_orders_count,
            "quarantine": q_orders_count,
            "duplicate": dup_orders_count,
            "quarantine_by_reason": q_orders_by_reason,
            "conservation_ok": True,
        },
        "storage_stats": {
            "raw": {"files": raw_files, "bytes": raw_bytes, "mb": round(raw_bytes / (1024 * 1024), 3)},
            "clean_parquet": {"files": clean_files, "bytes": clean_bytes, "mb": round(clean_bytes / (1024 * 1024), 3)},
            "quarantine_parquet": {"files": q_files, "bytes": q_bytes, "mb": round(q_bytes / (1024 * 1024), 3)},
        },
        "ground_truth_match": gt_match,
    }

    # Ghi summary ra tầng Serving (Parquet + JSON) để Dashboard hiển thị KPI chất lượng dữ liệu
    summary_rows = [
        ("clicks", raw_clicks_count, clean_clicks_count, q_clicks_count, dup_clicks_count, late_clicks_count),
        ("order_items", raw_orders_count, clean_orders_count, q_orders_count, dup_orders_count, 0),
        ("products", raw_products_count, clean_prod_count, q_prod_count, dup_prod_count, 0),
    ]
    spark.createDataFrame(
        summary_rows,
        ["table_name", "raw_count", "clean_count", "quarantine_count", "duplicate_count", "late_count"],
    ).coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f01_quality_summary")
    _write_json_to_uri(spark, f"{serving_uri}/f01_quality_summary.json", summary)

    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="F01 - Ingestion, Cleaning & Quarantine")
    parser.add_argument("--input", type=str, default="data_sample", help="Thu muc du lieu nguon")
    parser.add_argument("--mode", choices=["local", "docker"], default=None, help="Che do chay local hoac docker")
    parser.add_argument("--storage-root", type=str, default=None, help="Ghi de thu muc kho du lieu (dung cho benchmark)")
    parser.add_argument("--no-stage-raw", action="store_true", help="Doc truc tiep tu --input thay vi copy vao raw/")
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

    in_path = Path(args.input)
    if not in_path.is_absolute():
        in_path = PROJECT_ROOT / in_path

    spark, init_sec = create_spark_session("CS330_F01_IngestClean", mode=active_mode)
    try:
        summary = run_f01(spark, in_path, storage_paths, cfg, stage_to_raw=not args.no_stage_raw)
        print("============================================================")
        print(f"F01 COMPLETED | Init: {init_sec}s | Process: {summary['duration_sec']}s")
        print(
            f"Clicks: {summary['clicks']['raw']:,} = {summary['clicks']['clean']:,} clean "
            f"+ {summary['clicks']['quarantine']:,} quarantine + {summary['clicks']['duplicate']:,} dup"
        )
        print(
            f"Orders: {summary['order_items']['raw']:,} = {summary['order_items']['clean']:,} clean "
            f"+ {summary['order_items']['quarantine']:,} quarantine + {summary['order_items']['duplicate']:,} dup"
        )
        print(
            f"Storage: Raw={summary['storage_stats']['raw']['mb']} MB ({summary['storage_stats']['raw']['files']} files) -> "
            f"Clean Parquet={summary['storage_stats']['clean_parquet']['mb']} MB ({summary['storage_stats']['clean_parquet']['files']} files)"
        )
        print(f"Ground Truth Match: {summary['ground_truth_match']}")
        print("============================================================")
    finally:
        spark.stop()


if __name__ == "__main__":
    main()
