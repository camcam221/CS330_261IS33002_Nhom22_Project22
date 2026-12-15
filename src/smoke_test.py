"""Script kiểm chứng Bước 1: Kiểm tra PySpark 3.5.3, phân tầng lưu trữ Parquet và Kafka."""

import argparse
import platform
import sys
from pathlib import Path

# Đảm bảo import được `src.*` ngay cả khi chạy trực tiếp `python src/smoke_test.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from pyspark.sql import Row

from src.common.config_loader import (
    load_config,
    resolve_execution_mode,
    resolve_storage_paths,
)
from src.common.spark_session import create_spark_session


def ensure_storage_directories(spark, paths: dict) -> None:
    """Tạo sẵn 5 thư mục phân tầng (raw, clean, quarantine, serving, checkpoints) trên HDFS hoặc Local."""
    hadoop_conf = spark._jsc.hadoopConfiguration()
    jvm_path = spark._jvm.org.apache.hadoop.fs.Path
    jvm_fs = spark._jvm.org.apache.hadoop.fs.FileSystem

    for layer_name, uri in paths.items():
        target = jvm_path(uri)
        fs = target.getFileSystem(hadoop_conf)
        if not fs.exists(target):
            fs.mkdirs(target)
        print(f"  [OK] Tang {layer_name.upper():<12} -> {uri}")


def verify_parquet_roundtrip(spark, serving_uri: str) -> None:
    """Ghi thử 1 bảng Parquet 3 dòng rồi đọc ngược lại từ kho để xác nhận không lỗi I/O."""
    test_uri = f"{serving_uri.rstrip('/')}/_smoke_test"
    sample_rows = [
        Row(event_id="smoke_1", channel="organic", amount=100.0),
        Row(event_id="smoke_2", channel="facebook_ads", amount=250.0),
        Row(event_id="smoke_3", channel="google_ads", amount=320.0),
    ]
    df_write = spark.createDataFrame(sample_rows)
    df_write.write.mode("overwrite").parquet(test_uri)

    # Đọc lại từ đúng nơi vừa ghi (bắt buộc theo đặc tả đồ án)
    df_read = spark.read.parquet(test_uri)
    row_count = df_read.count()
    assert row_count == 3, f"Ky vong 3 dong nhung doc duoc {row_count} dong!"
    print(f"  [OK] Parquet round-trip thanh cong: ghi va doc lai {row_count} dong tai {test_uri}")

    # Dọn thư mục kiểm thử tạm
    hadoop_conf = spark._jsc.hadoopConfiguration()
    target = spark._jvm.org.apache.hadoop.fs.Path(test_uri)
    fs = target.getFileSystem(hadoop_conf)
    fs.delete(target, True)


def verify_kafka_topic(cfg: dict) -> None:
    """Kết nối tới Kafka KRaft broker và tạo sẵn topic click_events nếu chưa tồn tại."""
    from kafka.admin import KafkaAdminClient, NewTopic
    from kafka.errors import TopicAlreadyExistsError

    bootstrap = cfg["kafka"]["internal_bootstrap"]
    topic_name = cfg["kafka"]["topic_clicks"]
    num_partitions = int(cfg["kafka"]["num_partitions"])

    admin = KafkaAdminClient(bootstrap_servers=bootstrap, client_id="cs330_smoke_test")
    try:
        existing = admin.list_topics()
        if topic_name not in existing:
            try:
                admin.create_topics(
                    [NewTopic(name=topic_name, num_partitions=num_partitions, replication_factor=1)]
                )
                print(f"  [OK] Da tao Kafka topic '{topic_name}' ({num_partitions} partitions)")
            except TopicAlreadyExistsError:
                print(f"  [OK] Kafka topic '{topic_name}' da ton tai")
        else:
            print(f"  [OK] Kafka topic '{topic_name}' da san sang")
        print(f"  [OK] Danh sach topics tren {bootstrap}: {admin.list_topics()}")
    finally:
        admin.close()


def main() -> None:
    parser = argparse.ArgumentParser(description="Smoke Test Buoc 1 - CS330 De tai 22")
    parser.add_argument(
        "--mode",
        choices=["docker", "local"],
        default=None,
        help="Chon 'docker' de kiem tra HDFS+Kafka hoac 'local' de kiem tra PySpark tren may host.",
    )
    args = parser.parse_args()

    cfg = load_config()
    active_mode = resolve_execution_mode(args.mode)
    paths = resolve_storage_paths(cfg, mode=active_mode)

    print("============================================================")
    print(f"CS330 - LHP {cfg['project']['class_code']} - {cfg['project']['group']} - Smoke Test ({active_mode.upper()})")
    print(f"Python: {sys.version.split()[0]} | OS: {platform.system()} {platform.release()}")

    spark, init_time_sec = create_spark_session(
        app_name="CS330_Step1_SmokeTest",
        mode=active_mode,
        driver_memory="1g" if active_mode == "local" else None,
        shuffle_partitions=8,
    )
    try:
        java_ver = spark._jvm.java.lang.System.getProperty("java.version")
        print(f"Spark: {spark.version} | Java: {java_ver} | Init time: {init_time_sec}s")
        print(f"Session TimeZone: {spark.conf.get('spark.sql.session.timeZone')}")

        print("\n[1] Khoi tao 5 tang luu tru:")
        ensure_storage_directories(spark, paths)

        print("\n[2] Kiem tra ghi & doc lai Parquet:")
        verify_parquet_roundtrip(spark, paths["serving"])

        if active_mode == "docker":
            print("\n[3] Kiem tra ket noi Kafka KRaft:")
            verify_kafka_topic(cfg)
        else:
            print("\n[3] Bo qua kiem tra Kafka trong local mode (se kiem tra khi bat Docker stack).")

        print("\nALL STEP 1 SMOKE TESTS PASSED")
        print("============================================================")
    finally:
        spark.stop()


if __name__ == "__main__":
    main()
