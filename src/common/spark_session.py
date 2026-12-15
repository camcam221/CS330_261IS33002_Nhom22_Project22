"""Khởi tạo SparkSession chuẩn hóa cho cả Docker (HDFS/Kafka) và Local Windows."""

import os
import shutil
import sys
import time
from pathlib import Path
from typing import Dict, Optional, Tuple

from pyspark.sql import SparkSession

from src.common.config_loader import PROJECT_ROOT, load_config, resolve_execution_mode


def _find_windows_java_home() -> Optional[str]:
    """Tìm thư mục cài đặt Java 64-bit thực tế trên Windows (tránh thư mục symlink javapath)."""
    candidates = []
    for base in [
        Path(r"C:\Program Files\Eclipse Adoptium"),
        Path(r"C:\Program Files\Microsoft"),
        Path(r"C:\Program Files\Java"),
        Path(r"C:\Program Files\Amazon Corretto"),
    ]:
        if base.is_dir():
            for child in sorted(base.iterdir(), reverse=True):
                if (child / "bin" / "java.exe").exists():
                    candidates.append(str(child))
    if candidates:
        return candidates[0]

    java_exe = shutil.which("java")
    if java_exe:
        resolved = Path(java_exe).resolve()
        if "javapath" not in str(resolved).lower():
            return str(resolved.parent.parent)
    return None


def _setup_windows_hadoop_env() -> None:
    """Cấu hình HADOOP_HOME và JAVA_HOME tự động khi chạy PySpark trực tiếp trên Windows."""
    if os.name != "nt":
        return

    hadoop_dir = PROJECT_ROOT / ".hadoop"
    winutils_path = hadoop_dir / "bin" / "winutils.exe"
    if winutils_path.exists():
        os.environ["HADOOP_HOME"] = str(hadoop_dir)
        hadoop_bin = str(hadoop_dir / "bin")
        if hadoop_bin not in os.environ.get("PATH", ""):
            os.environ["PATH"] = f"{hadoop_bin};{os.environ.get('PATH', '')}"

    # Tự dò JAVA_HOME thực tế nếu chưa cấu hình (tránh javapath chứa dấu ngoặc (x86) làm hỏng spark-class2.cmd)
    current_java_home = os.environ.get("JAVA_HOME", "")
    if not current_java_home or "javapath" in current_java_home.lower() or not Path(current_java_home, "bin", "java.exe").exists():
        found_java = _find_windows_java_home()
        if found_java:
            os.environ["JAVA_HOME"] = found_java


def _discover_extra_jars() -> str:
    """Tìm các file JAR bổ sung (như Kafka Connector) trong /opt/spark-extra-jars hoặc .spark-jars."""
    candidate_dirs = [Path("/opt/spark-extra-jars"), PROJECT_ROOT / ".spark-jars"]
    jars = []
    for jar_dir in candidate_dirs:
        if jar_dir.is_dir():
            jars.extend(str(p) for p in sorted(jar_dir.glob("*.jar")))
    return ",".join(jars)


def create_spark_session(
    app_name: str,
    mode: Optional[str] = None,
    master: Optional[str] = None,
    driver_memory: Optional[str] = None,
    shuffle_partitions: Optional[int] = None,
    extra_conf: Optional[Dict[str, str]] = None,
) -> Tuple[SparkSession, float]:
    """
    Khởi tạo SparkSession và trả về tuple (spark, init_time_sec).
    Tách riêng init_time_sec để phục vụ đo benchmark chính xác ở Bước 7.
    """
    t0 = time.perf_counter()
    cfg = load_config()
    active_mode = resolve_execution_mode(mode)

    _setup_windows_hadoop_env()

    # Đảm bảo worker của PySpark dùng đúng interpreter Python 3.11 hiện tại (tránh lệch phiên bản Python)
    os.environ["PYSPARK_PYTHON"] = sys.executable
    os.environ["PYSPARK_DRIVER_PYTHON"] = sys.executable

    spark_cfg = cfg["spark"]
    resolved_master = master or spark_cfg["master"]
    resolved_driver_mem = driver_memory or os.getenv("SPARK_DRIVER_MEMORY") or spark_cfg["driver_memory"]
    resolved_shuffle = shuffle_partitions or int(spark_cfg["shuffle_partitions"])

    builder = (
        SparkSession.builder.appName(app_name)
        .master(resolved_master)
        .config("spark.driver.memory", resolved_driver_mem)
        .config("spark.sql.shuffle.partitions", str(resolved_shuffle))
        # Ép toàn bộ hệ thống xử lý thời gian ở chuẩn UTC để không bị lệch múi giờ khi join/window
        .config("spark.sql.session.timeZone", cfg["timezone"]["storage_tz"])
        .config("spark.sql.parquet.compression.codec", "snappy")
    )

    if active_mode == "docker":
        builder = (
            builder.config("spark.hadoop.fs.defaultFS", cfg["hdfs"]["namenode_uri"])
            .config("spark.hadoop.dfs.client.use.datanode.hostname", "true")
        )

    extra_jars = _discover_extra_jars()
    if extra_jars:
        builder = builder.config("spark.jars", extra_jars)

    if extra_conf:
        for key, value in extra_conf.items():
            builder = builder.config(key, value)

    spark = builder.getOrCreate()
    spark.sparkContext.setLogLevel("WARN")
    init_time_sec = round(time.perf_counter() - t0, 4)
    return spark, init_time_sec
