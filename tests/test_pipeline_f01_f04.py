"""
Bộ kiểm thử tự động pytest cho F01 - F05 trên dữ liệu nhỏ (~20 dòng) có đáp án tính tay (CS330 Đề tài 22).

Quy ước tính tay bộ mẫu:
- Products (5 dòng): P01 (Electronics, 100.0), P02 (Fashion, 50.0), P03 (Home, 30.0), P04 (Books, 20.0), P05 (Grocery, 10.0).
- Clicks (20 dòng):
  + 14 dòng Clean hợp lệ (trong đó có 1 dòng đến muộn 180s ở phiên S05).
  + 4 dòng Quarantine:
      * C15: missing_product_id (product_id=null ở view)
      * C16: invalid_event_type (event_type="hover")
      * C17: unknown_product_id (product_id="P999")
      * C18: invalid_timestamp (event_time="bad-ts")
  + 2 dòng Duplicate:
      * C19: trùng C01 (event_id="E01", ingest_ts trễ hơn)
      * C20: trùng C03 (event_id="E03")
  => Bảo toàn Clicks: 20 = 14 clean + 4 quarantine + 2 duplicate.
- Phân tích Funnel tính tay trên 5 phiên sạch:
  + S01 (organic, mobile): view(10:00:00) -> cart(10:01:00) -> purchase(10:02:00) -> purchase(10:02:30, trùng purchase trong phiên) => View=1, Cart=1, Purchase=1.
  + S02 (facebook_ads, desktop): view(10:05:00) -> cart(10:06:00) => View=1, Cart=1, Purchase=0.
  + S03 (google_ads, mobile): cart(10:10:00) -> view(10:11:00) => cart xảy ra TRƯỚC view nên KHÔNG hợp lệ => View=1, Cart=0, Purchase=0.
  + S04 (email, desktop): view(10:20:00) -> cart(10:21:00) -> purchase(10:22:00) => View=1, Cart=1, Purchase=1.
  + S05 (organic, mobile): view(10:30:00, ingest=10:33:00 -> late 180s) => View=1, Cart=0, Purchase=0.
  => Tổng Funnel: 5 view -> 3 cart (60.0%) -> 2 purchase (66.67% của cart, 40.0% của view).
- Order Items (7 dòng):
  + O01-1 (S01, P01, qty=2, unit_price=80.0, completed) => +$160.00 (organic, Electronics)
  + O02-1 (S04, P02, qty=1, unit_price=40.0, cancelled) => $0.00
  + O02-2 (S04, P03, qty=1, unit_price=25.0, refunded)  => $0.00
  + O03-1 (S04, P04, qty=1, unit_price=15.0, completed) => +$15.00 (email, Books)
  + O04-1 (S01, P01, qty=0, unit_price=80.0, completed) => Quarantine (invalid_qty_or_price)
  + O05-1 (S01, P999, qty=1, unit_price=10.0, completed)=> Quarantine (unknown_product_id)
  + O01-1 (bản sao trùng khóa O01, line_id=1)          => Duplicate
  => Bảo toàn Orders: 7 = 4 clean + 2 quarantine + 1 duplicate.
  => Tổng doanh thu thuần completed = $160.00 + $15.00 = $175.00.
"""

import json
import os
import sys
from pathlib import Path

# Tự động thêm thư mục gốc dự án vào sys.path
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import pytest
from pyspark.sql import Row, SparkSession
from pyspark.sql import functions as F

from src.common.config_loader import load_config
from src.common.schemas import (
    CLICK_RAW_SCHEMA,
    ORDER_ITEM_RAW_SCHEMA,
    PRODUCT_RAW_SCHEMA,
)
from src.common.spark_session import create_spark_session
from src.jobs.f01_ingest_clean import (
    clean_clicks_df,
    clean_order_items_df,
    clean_products_df,
)
from src.jobs.f02_f04_analytics import (
    compute_high_view_low_conversion,
    compute_net_revenue,
    compute_session_funnel,
)
from src.jobs.f05_structured_streaming import run_streaming_job


@pytest.fixture(scope="session")
def spark() -> SparkSession:
    s, _ = create_spark_session(
        app_name="CS330_Pytest_Suite",
        mode="local",
        master="local[2]",
        driver_memory="1g",
        shuffle_partitions=4,
    )
    yield s
    s.stop()


@pytest.fixture(scope="session")
def hand_crafted_dfs(spark: SparkSession):
    cfg = load_config()
    rules = cfg["domain_rules"]

    prod_rows = [
        Row(product_id="P01", category="Electronics", list_price=100.0, _corrupt_record=None),
        Row(product_id="P02", category="Fashion", list_price=50.0, _corrupt_record=None),
        Row(product_id="P03", category="Home", list_price=30.0, _corrupt_record=None),
        Row(product_id="P04", category="Books", list_price=20.0, _corrupt_record=None),
        Row(product_id="P05", category="Grocery", list_price=10.0, _corrupt_record=None),
    ]
    df_raw_prod = spark.createDataFrame(prod_rows, schema=PRODUCT_RAW_SCHEMA)

    click_rows = [
        # S01: view -> cart -> purchase -> purchase (trùng purchase trong session)
        Row("E01", "U01", "S01", "2026-01-10T10:00:00Z", "2026-01-10T10:00:02Z", "view", "P01", "organic", "mobile", None),
        Row("E02", "U01", "S01", "2026-01-10T10:01:00Z", "2026-01-10T10:01:02Z", "cart", "P01", "organic", "mobile", None),
        Row("E03", "U01", "S01", "2026-01-10T10:02:00Z", "2026-01-10T10:02:02Z", "purchase", "P01", "organic", "mobile", None),
        Row("E04", "U01", "S01", "2026-01-10T10:02:30Z", "2026-01-10T10:02:32Z", "purchase", "P01", "organic", "mobile", None),
        # S02: view -> cart (không mua)
        Row("E05", "U02", "S02", "2026-01-10T10:05:00Z", "2026-01-10T10:05:03Z", "view", "P01", "facebook_ads", "desktop", None),
        Row("E06", "U02", "S02", "2026-01-10T10:06:00Z", "2026-01-10T10:06:03Z", "cart", "P01", "facebook_ads", "desktop", None),
        # S03: cart trước view (lệch thứ tự thời gian -> cart KHÔNG hợp lệ)
        Row("E07", "U03", "S03", "2026-01-10T10:10:00Z", "2026-01-10T10:10:02Z", "cart", "P02", "google_ads", "mobile", None),
        Row("E08", "U03", "S03", "2026-01-10T10:11:00Z", "2026-01-10T10:11:02Z", "view", "P02", "google_ads", "mobile", None),
        # S04: view -> cart -> purchase
        Row("E09", "U04", "S04", "2026-01-10T10:20:00Z", "2026-01-10T10:20:02Z", "view", "P04", "email", "desktop", None),
        Row("E10", "U04", "S04", "2026-01-10T10:21:00Z", "2026-01-10T10:21:02Z", "cart", "P04", "email", "desktop", None),
        Row("E11", "U04", "S04", "2026-01-10T10:22:00Z", "2026-01-10T10:22:02Z", "purchase", "P04", "email", "desktop", None),
        # S05: view đến muộn 180s (vẫn Clean) + thêm 2 view P01 ở S03/S04 để test F04
        Row("E12", "U05", "S05", "2026-01-10T10:30:00Z", "2026-01-10T10:33:00Z", "view", "P01", "organic", "mobile", None),
        Row("E13", "U03", "S03", "2026-01-10T10:11:20Z", "2026-01-10T10:11:22Z", "view", "P01", "google_ads", "mobile", None),
        Row("E14", "U04", "S04", "2026-01-10T10:20:20Z", "2026-01-10T10:20:22Z", "view", "P02", "email", "desktop", None),
        # 4 dòng Quarantine
        Row("Q01", "U06", "S06", "2026-01-10T10:40:00Z", "2026-01-10T10:40:02Z", "view", None, "organic", "mobile", None),
        Row("Q02", "U06", "S06", "2026-01-10T10:41:00Z", "2026-01-10T10:41:02Z", "hover", "P01", "organic", "mobile", None),
        Row("Q03", "U06", "S06", "2026-01-10T10:42:00Z", "2026-01-10T10:42:02Z", "view", "P999", "organic", "mobile", None),
        Row("Q04", "U06", "S06", "bad-ts", "2026-01-10T10:43:00Z", "view", "P01", "organic", "mobile", None),
        # 2 dòng Duplicate
        Row("E01", "U01", "S01", "2026-01-10T10:00:00Z", "2026-01-10T10:00:08Z", "view", "P01", "organic", "mobile", None),
        Row("E03", "U01", "S01", "2026-01-10T10:02:00Z", "2026-01-10T10:02:02Z", "purchase", "P01", "organic", "mobile", None),
    ]
    df_raw_clicks = spark.createDataFrame(click_rows, schema=CLICK_RAW_SCHEMA)

    order_rows = [
        Row("O01", 1, "S01", "U01", "P01", "2026-01-10T10:02:00Z", 2, 80.0, "completed", None),
        Row("O02", 1, "S04", "U04", "P02", "2026-01-10T10:22:00Z", 1, 40.0, "cancelled", None),
        Row("O02", 2, "S04", "U04", "P03", "2026-01-10T10:22:00Z", 1, 25.0, "refunded", None),
        Row("O03", 1, "S04", "U04", "P04", "2026-01-10T10:22:00Z", 1, 15.0, "completed", None),
        # 2 dòng Quarantine
        Row("O04", 1, "S01", "U01", "P01", "2026-01-10T10:02:00Z", 0, 80.0, "completed", None),
        Row("O05", 1, "S01", "U01", "P999", "2026-01-10T10:02:00Z", 1, 10.0, "completed", None),
        # 1 dòng Duplicate
        Row("O01", 1, "S01", "U01", "P01", "2026-01-10T10:02:00Z", 2, 80.0, "completed", None),
    ]
    df_raw_orders = spark.createDataFrame(order_rows, schema=ORDER_ITEM_RAW_SCHEMA)

    df_clean_prod, df_q_prod, df_dup_prod = clean_products_df(df_raw_prod, rules["categories"])
    df_clean_clicks, df_q_clicks, df_dup_clicks = clean_clicks_df(
        df_raw_clicks, df_clean_prod, rules["event_types"], rules["channels"], rules["devices"]
    )
    df_clean_orders, df_q_orders, df_dup_orders = clean_order_items_df(
        df_raw_orders, df_clean_prod, rules["order_statuses"]
    )

    return {
        "raw_clicks": df_raw_clicks,
        "clean_prod": df_clean_prod,
        "q_prod": df_q_prod,
        "dup_prod": df_dup_prod,
        "clean_clicks": df_clean_clicks,
        "q_clicks": df_q_clicks,
        "dup_clicks": df_dup_clicks,
        "raw_orders": df_raw_orders,
        "clean_orders": df_clean_orders,
        "q_orders": df_q_orders,
        "dup_orders": df_dup_orders,
    }


def test_f01_clicks_conservation_and_reasons(hand_crafted_dfs):
    clean_cnt = hand_crafted_dfs["clean_clicks"].count()
    q_cnt = hand_crafted_dfs["q_clicks"].count()
    dup_cnt = hand_crafted_dfs["dup_clicks"].count()

    assert clean_cnt == 14
    assert q_cnt == 4
    assert dup_cnt == 2
    assert clean_cnt + q_cnt + dup_cnt == 20

    reasons = {r["error_reason"] for r in hand_crafted_dfs["q_clicks"].select("error_reason").collect()}
    assert reasons == {"missing_product_id", "invalid_event_type", "unknown_product_id", "invalid_timestamp"}

    late_cnt = hand_crafted_dfs["clean_clicks"].filter(F.col("is_late") == True).count()
    assert late_cnt == 1


def test_f01_orders_conservation_and_reasons(hand_crafted_dfs):
    clean_cnt = hand_crafted_dfs["clean_orders"].count()
    q_cnt = hand_crafted_dfs["q_orders"].count()
    dup_cnt = hand_crafted_dfs["dup_orders"].count()

    assert clean_cnt == 4
    assert q_cnt == 2
    assert dup_cnt == 1
    assert clean_cnt + q_cnt + dup_cnt == 7

    reasons = {r["error_reason"] for r in hand_crafted_dfs["q_orders"].select("error_reason").collect()}
    assert reasons == {"invalid_qty_or_price", "unknown_product_id"}


def test_f02_session_funnel_temporal_order_and_dedup(hand_crafted_dfs):
    df_daily, df_ch = compute_session_funnel(hand_crafted_dfs["clean_clicks"])
    totals = df_daily.agg(
        F.sum("total_sessions").alias("ts"),
        F.sum("view_sessions").alias("vs"),
        F.sum("cart_sessions").alias("cs"),
        F.sum("purchase_sessions").alias("ps"),
    ).collect()[0]

    assert int(totals["ts"]) == 5
    assert int(totals["vs"]) == 5
    assert int(totals["cs"]) == 3  # S03 bị loại vì cart trước view
    assert int(totals["ps"]) == 2  # S01 chỉ tính 1 purchase dù có 2 sự kiện purchase

    by_ch = {r["channel"]: r for r in df_ch.collect()}
    assert int(by_ch["google_ads"]["cart_sessions"]) == 0
    assert int(by_ch["organic"]["purchase_sessions"]) == 1
    assert pytest.approx(float(by_ch["organic"]["view_to_cart_rate"]), rel=1e-6) == 0.5


def test_f03_net_revenue_exact_match(hand_crafted_dfs):
    df_rev = compute_net_revenue(
        hand_crafted_dfs["clean_orders"],
        hand_crafted_dfs["clean_clicks"],
        hand_crafted_dfs["clean_prod"],
    )
    total_rev = float(df_rev.agg(F.sum("net_revenue").alias("s")).collect()[0]["s"])
    assert total_rev == pytest.approx(175.00, abs=1e-6)

    rows = {(r["channel"], r["category"]): float(r["net_revenue"]) for r in df_rev.collect()}
    assert rows[("organic", "Electronics")] == pytest.approx(160.00, abs=1e-6)
    assert rows[("email", "Books")] == pytest.approx(15.00, abs=1e-6)
    assert rows[("email", "Fashion")] == pytest.approx(0.00, abs=1e-6)
    assert rows[("email", "Home")] == pytest.approx(0.00, abs=1e-6)


def test_f04_high_view_low_conversion_threshold(hand_crafted_dfs):
    # Ngưỡng = 2: P01 có 4 view_sessions (S01, S02, S03, S05) & 1 purchase (S01) => 0.25
    # P02 có 2 view_sessions (S03, S04) & 0 purchase => 0.00
    df_top2, df_cd2 = compute_high_view_low_conversion(
        hand_crafted_dfs["clean_clicks"],
        hand_crafted_dfs["clean_prod"],
        min_view_sessions=2,
    )
    top_rows = df_top2.collect()
    assert [r["product_id"] for r in top_rows] == ["P02", "P01"]
    assert float(top_rows[0]["conversion_rate"]) == pytest.approx(0.0, abs=1e-6)
    assert float(top_rows[1]["conversion_rate"]) == pytest.approx(0.25, abs=1e-6)
    assert df_cd2.count() >= 2

    # Ngưỡng mặc định 100 phải lọc sạch vì bộ test chỉ có 5 session
    df_top100, _ = compute_high_view_low_conversion(
        hand_crafted_dfs["clean_clicks"],
        hand_crafted_dfs["clean_prod"],
        min_view_sessions=100,
    )
    assert df_top100.count() == 0


def test_f05_streaming_watermark_and_checkpoint_idempotency(spark: SparkSession, tmp_path: Path):
    """
    Kiểm tra F05 Structured Streaming:
    - File 1: cửa sổ 10:00 (2 clicks) + 10:05 (1 click) -> Watermark tiến lên sau 10:05.
    - File 2: cửa sổ 10:25 (1 click, đẩy watermark qua 10:15) + bản ghi đến muộn trong cửa sổ 10:00
      (trễ 25 phút > watermark 10 phút -> bị loại bởi watermark) + bản ghi trùng E_S1.
    - Chạy lại cùng checkpointLocation khi không có file mới -> tổng số click KHÔNG bị nhân đôi.
    """
    cfg = load_config()
    stream_in = tmp_path / "stream_in"
    staging = tmp_path / "staging"
    serving = tmp_path / "serving"
    ckpt = tmp_path / "checkpoints"
    stream_in.mkdir(parents=True)
    staging.mkdir(parents=True)

    batch1 = [
        {"event_id": "ES1", "user_id": "U1", "session_id": "S1", "event_time": "2026-01-10T10:01:00Z", "ingest_time": "2026-01-10T10:01:02Z", "event_type": "view", "product_id": "P01", "channel": "organic", "device": "mobile"},
        {"event_id": "ES2", "user_id": "U2", "session_id": "S2", "event_time": "2026-01-10T10:25:00Z", "ingest_time": "2026-01-10T10:25:02Z", "event_type": "view", "product_id": "P01", "channel": "google_ads", "device": "desktop"},
    ]
    tmp_f1 = staging / "part01.json"
    tmp_f1.write_text("\n".join(json.dumps(x) for x in batch1) + "\n", encoding="utf-8")
    os.replace(tmp_f1, stream_in / "part01.json")

    res1 = run_streaming_job(
        spark=spark,
        source_type="file",
        stream_input_dir=stream_in,
        serving_uri=str(serving),
        checkpoint_uri=str(ckpt),
        cfg=cfg,
        watermark_delay="10 minutes",
        window_duration="5 minutes",
        trigger_sec=1.0,
        max_idle_sec=3.0,
    )
    assert res1["total_clicks_in_sink"] == 2

    # File 2: 1 bản ghi trùng ES1, 1 bản ghi trễ sâu ở 10:02 (watermark đã ở 10:15 -> bị drop), 1 bản ghi mới 10:26
    batch2 = [
        {"event_id": "ES1", "user_id": "U1", "session_id": "S1", "event_time": "2026-01-10T10:01:00Z", "ingest_time": "2026-01-10T10:01:05Z", "event_type": "view", "product_id": "P01", "channel": "organic", "device": "mobile"},
        {"event_id": "ES_LATE_DROP", "user_id": "U3", "session_id": "S3", "event_time": "2026-01-10T10:02:00Z", "ingest_time": "2026-01-10T10:26:00Z", "event_type": "view", "product_id": "P01", "channel": "organic", "device": "mobile"},
        {"event_id": "ES3", "user_id": "U4", "session_id": "S4", "event_time": "2026-01-10T10:26:00Z", "ingest_time": "2026-01-10T10:26:02Z", "event_type": "cart", "product_id": "P01", "channel": "google_ads", "device": "desktop"},
    ]
    tmp_f2 = staging / "part02.json"
    tmp_f2.write_text("\n".join(json.dumps(x) for x in batch2) + "\n", encoding="utf-8")
    os.replace(tmp_f2, stream_in / "part02.json")

    res2 = run_streaming_job(
        spark=spark,
        source_type="file",
        stream_input_dir=stream_in,
        serving_uri=str(serving),
        checkpoint_uri=str(ckpt),
        cfg=cfg,
        watermark_delay="10 minutes",
        window_duration="5 minutes",
        trigger_sec=1.0,
        max_idle_sec=3.0,
    )
    # Chỉ nhận thêm ES3 -> tổng 3 clicks trong sink (ES1 trùng & ES_LATE_DROP bị watermark loại)
    assert res2["total_clicks_in_sink"] == 3

    # Khởi động lại lần 3 trên cùng checkpointLocation (không có file mới) -> phải giữ nguyên 3, không nhân đôi
    res3 = run_streaming_job(
        spark=spark,
        source_type="file",
        stream_input_dir=stream_in,
        serving_uri=str(serving),
        checkpoint_uri=str(ckpt),
        cfg=cfg,
        watermark_delay="10 minutes",
        window_duration="5 minutes",
        trigger_sec=1.0,
        max_idle_sec=2.0,
    )
    assert res3["total_clicks_in_sink"] == 3
