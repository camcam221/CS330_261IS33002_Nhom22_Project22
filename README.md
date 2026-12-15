# CS330 - Big Data | LHP: 261IS33002 | Nhóm 22 | Đề tài 22
# Phân tích hành vi mua sắm đa kênh (Omnichannel Shopping Behavior Analytics)

## 1. Cấu trúc thư mục dự án
- `configs/`: Cấu hình tập trung (`pipeline_config.yaml`).
- `docker/`: Dockerfile cài Java 17, Python 3.11, PySpark 3.5.3 và 4 Kafka connector JARs.
- `generator/`: Data Generator CLI sinh dữ liệu S/M/L, skew, lỗi tiêm có chủ đích và `ground_truth.json`.
- `src/common/`: Nạp cấu hình, khai báo schema tường minh (`StructType`), khởi tạo `SparkSession` chuẩn UTC.
- `src/jobs/`: Các job PySpark F01 (Ingestion & Cleaning), F02 (Funnel), F03 (Net Revenue), F04 (High-View Low-Conversion), F05 (Structured Streaming).
- `src/dashboard/`: Ứng dụng Streamlit Dashboard.
- `tests/`: Bộ kiểm thử tự động `pytest` trên bộ dữ liệu đối chứng tính tay.
- `data_sample/`: Mẫu dữ liệu nhỏ (1.000 - 10.000 dòng) kèm sẵn khi nộp bài.
- `reports/`: Kết quả benchmark và báo cáo Word chuẩn 11 bước ĐH Thăng Long.

## 2. Chế độ chạy
Dự án hỗ trợ 2 chế độ:
1. **Docker Mode (`--mode docker`)**: Chạy trọn cụm HDFS (NameNode/DataNode) + Kafka KRaft + Spark 3.5 + Streamlit.
2. **Local Mode (`--mode local`)**: Chạy PySpark 3.5.3 trực tiếp qua `.venv` trên Windows (tạo phân tầng `data_lake/raw`, `clean`, `quarantine`, `serving`, `checkpoints`) để kiểm thử và phát triển nhanh.

## 3. Lệnh kiểm tra Bước 1
```powershell
# Kiểm tra nhanh ở Local Mode (qua .venv Python 3.11)
.\.venv\Scripts\python.exe -m src.smoke_test --mode local

# Khởi động cụm Docker (sau khi đã cài WSL2 + Docker Desktop)
docker compose up -d --build
docker exec cs330_spark_app python -m src.smoke_test --mode docker
```
- HDFS NameNode UI: http://localhost:9870
- Streamlit Dashboard: http://localhost:8501

## 4. Sinh dữ liệu & Đối chứng Ground Truth (Bước 2)
```powershell
# Sinh bộ mẫu nộp bài (5.000 clicks) vào data_sample/
.\.venv\Scripts\python.exe -m generator.generate_data --scale sample --seed 42 --start 2026-01-01 --end 2026-04-01 --output data_sample --batch-size 2500 --rate 100

# Sinh dữ liệu quy mô S (1M) / M (5M) / L (10M) vào data_generated/ (không commit lên Git)
.\.venv\Scripts\python.exe -m generator.generate_data --scale S --seed 42 --output data_generated/scale_S --batch-size 200000
.\.venv\Scripts\python.exe -m generator.generate_data --scale M --seed 42 --output data_generated/scale_M --batch-size 200000
.\.venv\Scripts\python.exe -m generator.generate_data --scale L --seed 42 --output data_generated/scale_L --batch-size 250000

# Kiểm chứng độc lập lại dữ liệu vừa sinh với ground_truth.json
.\.venv\Scripts\python.exe -m generator.verify_generated --input data_generated/scale_S
```
