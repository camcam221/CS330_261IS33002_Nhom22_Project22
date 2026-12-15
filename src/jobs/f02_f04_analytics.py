"""
F02, F03, F04 - Phân tích Hành vi Mua sắm Đa kênh bằng PySpark DataFrame/Spark SQL (CS330 Đề tài 22).

Nguyên tắc thiết kế:
- Bắt buộc đọc ngược lại dữ liệu từ kho Clean Parquet đã ghi ở F01 (không đọc trực tiếp từ Raw).
- F02 (Session Funnel): Theo session_id và thứ tự thời gian t_view <= t_cart <= t_purchase,
  không đếm purchase trùng trong cùng session, mẫu số từng bước là bước liền trước.
- F03 (Net Revenue): Chỉ dòng status == 'completed' cộng dương sum(qty * unit_price) dùng DECIMAL(18,2),
  cancelled/refunded = 0; nối channel từ session click & category từ product; đối chứng 100% ground_truth.json.
- F04 (High-View Low-Conversion): Lọc sản phẩm có >= min_view_sessions (mặc định 100), xếp tỷ lệ mua thấp nhất,
  kèm phân rã theo channel và device.
"""

import argparse
import json
import sys
import time
from decimal import Decimal
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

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
from src.common.spark_session import create_spark_session
from src.jobs.f01_ingest_clean import _write_json_to_uri


def compute_session_funnel(df_clean_clicks: DataFrame) -> Tuple[DataFrame, DataFrame]:
    """
    F02: Tính Session Funnel theo đúng thứ tự thời gian t_view <= t_cart <= t_purchase.
    Trả về (df_funnel_daily, df_funnel_by_channel).
    """
    # Thực hiện gom nhóm 1 lần duy nhất theo session_id để tránh quét/shuffle bảng clean clicks 3 lần.
    # Dùng Higher-Order Functions (filter, array_min) của Spark SQL để kiểm tra đúng chuỗi thời gian:
    # t1_view = lượt xem đầu tiên; t2_cart = lượt thêm giỏ sớm nhất >= t1_view; t3_buy = lượt mua sớm nhất >= t2_cart.
    # Cách này đảm bảo KHÔNG đếm trùng purchase trong 1 session và loại bỏ phiên lỗi thứ tự thời gian (cart trước view).
    df_sessions = (
        df_clean_clicks.groupBy("session_id")
        .agg(
            F.min("event_ts").alias("session_start_ts"),
            F.min_by("channel", "event_ts").alias("channel"),
            F.min_by("device", "event_ts").alias("device"),
            F.min(F.when(F.col("event_type") == "view", F.col("event_ts"))).alias("t1_view"),
            F.collect_set(F.when(F.col("event_type") == "cart", F.col("event_ts"))).alias("cart_ts_arr"),
            F.collect_set(F.when(F.col("event_type") == "purchase", F.col("event_ts"))).alias("buy_ts_arr"),
        )
        .withColumn("t2_cart", F.expr("array_min(filter(cart_ts_arr, x -> t1_view IS NOT NULL AND x >= t1_view))"))
        .withColumn("t3_buy", F.expr("array_min(filter(buy_ts_arr, x -> t2_cart IS NOT NULL AND x >= t2_cart))"))
        .withColumn("has_view", F.when(F.col("t1_view").isNotNull(), 1).otherwise(0))
        .withColumn("has_cart", F.when(F.col("t2_cart").isNotNull(), 1).otherwise(0))
        .withColumn("has_purchase", F.when(F.col("t3_buy").isNotNull(), 1).otherwise(0))
        # Lưu ngày theo UTC (chuẩn kho dữ liệu) và đồng thời chuyển đổi sang Asia/Ho_Chi_Minh (UTC+7) phục vụ hiển thị Dashboard
        .withColumn("session_date_utc", F.to_date(F.col("session_start_ts")))
        .withColumn("session_date_vn", F.to_date(F.from_utc_timestamp(F.col("session_start_ts"), "Asia/Ho_Chi_Minh")))
    )

    df_funnel_daily = (
        df_sessions.groupBy("session_date_utc", "session_date_vn", "channel", "device")
        .agg(
            F.count("*").alias("total_sessions"),
            F.sum("has_view").alias("view_sessions"),
            F.sum("has_cart").alias("cart_sessions"),
            F.sum("has_purchase").alias("purchase_sessions"),
        )
        .withColumn(
            "view_to_cart_rate",
            F.when(F.col("view_sessions") > 0, F.col("cart_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
        .withColumn(
            "cart_to_purchase_rate",
            F.when(F.col("cart_sessions") > 0, F.col("purchase_sessions") / F.col("cart_sessions")).otherwise(0.0),
        )
        .withColumn(
            "overall_conversion_rate",
            F.when(F.col("view_sessions") > 0, F.col("purchase_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
    )

    df_funnel_by_channel = (
        df_sessions.groupBy("channel")
        .agg(
            F.count("*").alias("total_sessions"),
            F.sum("has_view").alias("view_sessions"),
            F.sum("has_cart").alias("cart_sessions"),
            F.sum("has_purchase").alias("purchase_sessions"),
        )
        .withColumn(
            "view_to_cart_rate",
            F.when(F.col("view_sessions") > 0, F.col("cart_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
        .withColumn(
            "cart_to_purchase_rate",
            F.when(F.col("cart_sessions") > 0, F.col("purchase_sessions") / F.col("cart_sessions")).otherwise(0.0),
        )
        .withColumn(
            "overall_conversion_rate",
            F.when(F.col("view_sessions") > 0, F.col("purchase_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
        .orderBy(F.col("overall_conversion_rate").desc())
    )

    return df_funnel_daily, df_funnel_by_channel


def compute_net_revenue(
    df_clean_orders: DataFrame,
    df_clean_clicks: DataFrame,
    df_clean_products: DataFrame,
) -> DataFrame:
    """
    F03: Tính doanh thu thuần theo ngày (UTC & VN), kênh và ngành hàng.
    Chỉ đơn 'completed' cộng dương qty * unit_price; 'cancelled' và 'refunded' ghi nhận 0.00.
    Dùng DECIMAL(18, 2) để đối chứng chính xác 100% với ground_truth.json.
    """
    # Xác định kênh quảng cáo mở đầu của từng phiên từ bảng clicks; bảng product dùng Broadcast Join vì rất nhỏ
    session_channels = df_clean_clicks.groupBy("session_id").agg(
        F.min_by("channel", "event_ts").alias("channel")
    )
    prod_cats = F.broadcast(
        df_clean_products.select("product_id", F.col("category").alias("prod_category"))
    )

    df_joined = (
        df_clean_orders.join(session_channels, on="session_id", how="left")
        .join(prod_cats, on="product_id", how="left")
        .withColumn("channel", F.coalesce(F.col("channel"), F.lit("unknown")))
        .withColumn("category", F.coalesce(F.col("category"), F.col("prod_category"), F.lit("unknown")))
        .withColumn("order_date_utc", F.to_date(F.col("order_ts")))
        .withColumn("order_date_vn", F.to_date(F.from_utc_timestamp(F.col("order_ts"), "Asia/Ho_Chi_Minh")))
        # Ép kiểu sang số thập phân chính xác DECIMAL(18, 2) trước khi nhân và cộng tổng
        # nhằm loại bỏ sai số làm tròn dấu phẩy động (IEEE-754 float/double) khi đối chứng 100% ground_truth
        .withColumn(
            "line_net_revenue",
            F.when(
                F.col("status") == "completed",
                F.expr("CAST(ROUND(unit_price, 2) AS DECIMAL(18, 2)) * CAST(qty AS DECIMAL(18, 2))"),
            ).otherwise(F.lit(0).cast("DECIMAL(18, 2)")),
        )
    )

    df_revenue_daily = (
        df_joined.groupBy("order_date_utc", "order_date_vn", "channel", "category")
        .agg(
            F.sum("line_net_revenue").cast("DECIMAL(18, 2)").alias("net_revenue"),
            F.sum(F.when(F.col("status") == "completed", 1).otherwise(0)).alias("completed_items"),
            F.sum(F.when(F.col("status") == "cancelled", 1).otherwise(0)).alias("cancelled_items"),
            F.sum(F.when(F.col("status") == "refunded", 1).otherwise(0)).alias("refunded_items"),
            F.sum(F.when(F.col("status") == "completed", F.col("qty")).otherwise(0)).alias("completed_qty"),
        )
        .orderBy("order_date_utc", "channel", "category")
    )
    return df_revenue_daily


def compute_high_view_low_conversion(
    df_clean_clicks: DataFrame,
    df_clean_products: DataFrame,
    min_view_sessions: int = 100,
) -> Tuple[DataFrame, DataFrame]:
    """
    F04: Tìm top sản phẩm có lượt xem cao nhưng tỷ lệ session mua thấp (lọc >= min_view_sessions).
    Trả về (df_top_products, df_by_channel_device).
    """
    # Xác định từng cặp (sản phẩm, phiên, kênh, thiết bị) có view và có mua hợp lệ sau view hay không (1 phiên chỉ tính tối đa 1 lần)
    df_prod_sess = (
        df_clean_clicks.groupBy("product_id", "session_id", "channel", "device")
        .agg(
            F.min(F.when(F.col("event_type") == "view", F.col("event_ts"))).alias("t_view"),
            F.max(F.when(F.col("event_type") == "purchase", F.col("event_ts"))).alias("t_buy"),
        )
        .withColumn("has_view", F.when(F.col("t_view").isNotNull(), 1).otherwise(0))
        .withColumn(
            "has_buy",
            F.when(F.col("t_view").isNotNull() & F.col("t_buy").isNotNull() & (F.col("t_buy") >= F.col("t_view")), 1).otherwise(0),
        )
    )

    prod_ref = F.broadcast(df_clean_products.select("product_id", "category", "list_price"))

    df_top_products = (
        df_prod_sess.groupBy("product_id")
        .agg(
            F.sum("has_view").alias("view_sessions"),
            F.sum("has_buy").alias("purchase_sessions"),
        )
        .filter(F.col("view_sessions") >= min_view_sessions)
        .join(prod_ref, on="product_id", how="left")
        .withColumn(
            "conversion_rate",
            F.when(F.col("view_sessions") > 0, F.col("purchase_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
        .orderBy(F.col("conversion_rate").asc(), F.col("view_sessions").desc(), F.col("product_id").asc())
    )

    qualifying = F.broadcast(df_top_products.select("product_id", "category"))
    df_by_channel_device = (
        df_prod_sess.join(qualifying, on="product_id", how="inner")
        .groupBy("product_id", "category", "channel", "device")
        .agg(
            F.sum("has_view").alias("view_sessions"),
            F.sum("has_buy").alias("purchase_sessions"),
        )
        .withColumn(
            "conversion_rate",
            F.when(F.col("view_sessions") > 0, F.col("purchase_sessions") / F.col("view_sessions")).otherwise(0.0),
        )
        .orderBy("product_id", "channel", "device")
    )
    return df_top_products, df_by_channel_device


def run_f02_f04(
    spark: SparkSession,
    storage_paths: Dict[str, str],
    min_view_sessions: int = 100,
    ground_truth_path: Optional[Path] = None,
) -> Dict[str, Any]:
    """Đọc Clean Parquet từ F01, chạy F02-F04, ghi Serving Parquet và đối chứng ground_truth.json."""
    t0 = time.perf_counter()
    clean_uri = storage_paths["clean"].rstrip("/")
    serving_uri = storage_paths["serving"].rstrip("/")

    df_clean_clicks = spark.read.parquet(f"{clean_uri}/clicks")
    df_clean_orders = spark.read.parquet(f"{clean_uri}/order_items")
    df_clean_products = spark.read.parquet(f"{clean_uri}/products")

    # Cache nhẹ df_clean_clicks nếu kích thước vừa, hoặc để Spark AQE đọc trực tiếp Parquet
    df_funnel_daily, df_funnel_channel = compute_session_funnel(df_clean_clicks)
    df_funnel_daily.coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f02_funnel_daily")
    df_funnel_channel.coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f02_funnel_by_channel")

    df_rev_daily = compute_net_revenue(df_clean_orders, df_clean_clicks, df_clean_products)
    df_rev_daily.coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f03_net_revenue_daily")

    df_f04_top, df_f04_cd = compute_high_view_low_conversion(
        df_clean_clicks, df_clean_products, min_view_sessions=min_view_sessions
    )
    df_f04_top.coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f04_top_low_conversion")
    df_f04_cd.coalesce(1).write.mode("overwrite").parquet(f"{serving_uri}/f04_by_channel_device")

    # Đọc lại từ Serving để kiểm chứng số liệu
    rb_funnel = spark.read.parquet(f"{serving_uri}/f02_funnel_by_channel")
    funnel_totals = rb_funnel.agg(
        F.sum("view_sessions").alias("views"),
        F.sum("cart_sessions").alias("carts"),
        F.sum("purchase_sessions").alias("purchases"),
    ).collect()[0]

    rb_rev = spark.read.parquet(f"{serving_uri}/f03_net_revenue_daily")
    total_rev_dec = rb_rev.agg(F.sum("net_revenue").alias("tot")).collect()[0]["tot"] or Decimal("0.00")
    total_rev_float = float(total_rev_dec)

    f04_count = spark.read.parquet(f"{serving_uri}/f04_top_low_conversion").count()

    gt_match = None
    if ground_truth_path and ground_truth_path.exists():
        gt = json.loads(ground_truth_path.read_text(encoding="utf-8"))
        gt_total = Decimal(str(gt["net_revenue"]["completed_total"])).quantize(Decimal("0.01"))
        spark_total = Decimal(str(total_rev_dec)).quantize(Decimal("0.01"))

        # Kiểm tra theo từng kênh
        spark_by_ch = {
            r["channel"]: Decimal(str(r["rev"])).quantize(Decimal("0.01"))
            for r in rb_rev.groupBy("channel").agg(F.sum("net_revenue").alias("rev")).collect()
        }
        gt_by_ch = {
            k: Decimal(str(v)).quantize(Decimal("0.01"))
            for k, v in gt["net_revenue"]["by_channel"].items()
        }
        ch_ok = all(spark_by_ch.get(k, Decimal("0.00")) == v for k, v in gt_by_ch.items())

        # Kiểm tra theo từng category
        spark_by_cat = {
            r["category"]: Decimal(str(r["rev"])).quantize(Decimal("0.01"))
            for r in rb_rev.groupBy("category").agg(F.sum("net_revenue").alias("rev")).collect()
        }
        gt_by_cat = {
            k: Decimal(str(v)).quantize(Decimal("0.01"))
            for k, v in gt["net_revenue"]["by_category"].items()
        }
        cat_ok = all(spark_by_cat.get(k, Decimal("0.00")) == v for k, v in gt_by_cat.items())

        gt_match = {
            "total_revenue_exact_match": spark_total == gt_total,
            "spark_total_usd": float(spark_total),
            "ground_truth_total_usd": float(gt_total),
            "by_channel_exact_match": ch_ok,
            "by_category_exact_match": cat_ok,
            "funnel_views_match": int(funnel_totals["views"] or 0) == gt["funnel_reference"]["sessions_with_view"],
            "funnel_carts_match": int(funnel_totals["carts"] or 0) == gt["funnel_reference"]["sessions_with_cart"],
            "funnel_purchases_match": int(funnel_totals["purchases"] or 0) == gt["funnel_reference"]["sessions_with_purchase"],
        }
        assert gt_match["total_revenue_exact_match"] and ch_ok and cat_ok, f"F03 revenue mismatch: {gt_match}"

    duration_sec = round(time.perf_counter() - t0, 3)
    summary = {
        "duration_sec": duration_sec,
        "f02_funnel": {
            "view_sessions": int(funnel_totals["views"] or 0),
            "cart_sessions": int(funnel_totals["carts"] or 0),
            "purchase_sessions": int(funnel_totals["purchases"] or 0),
        },
        "f03_net_revenue_total": total_rev_float,
        "f04_qualifying_products_count": f04_count,
        "min_view_sessions": min_view_sessions,
        "ground_truth_match": gt_match,
    }
    _write_json_to_uri(spark, f"{serving_uri}/f02_f04_summary.json", summary)
    return summary


def main() -> None:
    parser = argparse.ArgumentParser(description="F02-F04 - Batch Analytics")
    parser.add_argument("--mode", choices=["local", "docker"], default=None)
    parser.add_argument("--storage-root", type=str, default=None)
    parser.add_argument("--ground-truth", type=str, default="data_sample/ground_truth.json")
    parser.add_argument("--min-view-sessions", type=int, default=100)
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

    gt_path = Path(args.ground_truth) if args.ground_truth else None
    if gt_path and not gt_path.is_absolute():
        gt_path = PROJECT_ROOT / gt_path

    spark, init_sec = create_spark_session("CS330_F02_F04_Analytics", mode=active_mode)
    try:
        res = run_f02_f04(
            spark,
            storage_paths,
            min_view_sessions=args.min_view_sessions,
            ground_truth_path=gt_path,
        )
        print("============================================================")
        print(f"F02-F04 COMPLETED | Init: {init_sec}s | Process: {res['duration_sec']}s")
        print(f"F02 Funnel: {res['f02_funnel']}")
        print(f"F03 Net Revenue: ${res['f03_net_revenue_total']:,.2f}")
        print(f"F04 Products (>= {res['min_view_sessions']} views): {res['f04_qualifying_products_count']}")
        print(f"Ground Truth Match: {res['ground_truth_match']}")
        print("============================================================")
    finally:
        spark.stop()


if __name__ == "__main__":
    main()
