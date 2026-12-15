"""Khai báo Schema tường minh (Explicit StructType) cho 3 bảng nguồn của Đề tài 22."""

from pyspark.sql.types import (
    DoubleType,
    IntegerType,
    StringType,
    StructField,
    StructType,
)

# 1. Schema bảng click (JSON):
# Lưu ý: event_time và ingest_time đọc ở dạng StringType trước ở tầng Raw
# để F01 bắt các bản ghi sai định dạng thời gian đưa vào Quarantine thay vì âm thầm ép thành null.
# Cột _corrupt_record dùng cho chế độ PERMISSIVE để giữ lại dòng JSON hỏng cú pháp.
CLICK_RAW_SCHEMA = StructType(
    [
        StructField("event_id", StringType(), True),
        StructField("user_id", StringType(), True),
        StructField("session_id", StringType(), True),
        StructField("event_time", StringType(), True),
        StructField("ingest_time", StringType(), True),
        StructField("event_type", StringType(), True),
        StructField("product_id", StringType(), True),
        StructField("channel", StringType(), True),
        StructField("device", StringType(), True),
        StructField("_corrupt_record", StringType(), True),
    ]
)

# 2. Schema bảng order_item (CSV / Parquet):
# Giữ nguyên cấu trúc 9 cột nghiệp vụ + cột _corrupt_record khi đọc CSV PERMISSIVE.
ORDER_ITEM_RAW_SCHEMA = StructType(
    [
        StructField("order_id", StringType(), True),
        StructField("line_id", IntegerType(), True),
        StructField("session_id", StringType(), True),
        StructField("user_id", StringType(), True),
        StructField("product_id", StringType(), True),
        StructField("order_time", StringType(), True),
        StructField("qty", IntegerType(), True),
        StructField("unit_price", DoubleType(), True),
        StructField("status", StringType(), True),
        StructField("_corrupt_record", StringType(), True),
    ]
)

# 3. Schema bảng product (CSV / Parquet):
PRODUCT_RAW_SCHEMA = StructType(
    [
        StructField("product_id", StringType(), True),
        StructField("category", StringType(), True),
        StructField("list_price", DoubleType(), True),
        StructField("_corrupt_record", StringType(), True),
    ]
)
