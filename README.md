# CS330 – Big Data | LHP: `261IS33002` | Nhóm `22` | Đề tài 22
# Phân tích Hành vi Mua sắm Đa kênh (Omnichannel Shopping Behavior Analytics)

Hệ thống xây dựng **Data Pipeline mở rộng** cho sàn thương mại điện tử đa kênh sử dụng **Python 3.11**, **PySpark 3.5.3**, **HDFS Parquet** (phân tầng `Raw → Clean/Quarantine → Serving`), **Apache Kafka KRaft / File Stream** và **Streamlit Dashboard**, kèm đầy đủ kiểm thử tự động `pytest`, đo hiệu năng đa quy mô **S / M / L (1M → 10M sự kiện)**, bộ sơ đồ chuẩn **Draw.io**, **Báo cáo Word 11 bước ĐH Thăng Long** và **Slide thuyết trình PowerPoint**.

> 📖 **Xem tài liệu hướng dẫn vận hành chi tiết, kịch bản demo, mẹo ghi điểm và 15 câu hỏi vấn đáp:** [`HUONG_DAN_DEMO_THUYET_TRINH_VAN_DAP.md`](./HUONG_DAN_DEMO_THUYET_TRINH_VAN_DAP.md)

---

## 1. Kiến trúc Pipeline Tổng thể

![Kiến trúc Pipeline CS330 Đề tài 22](./reports/figures/fig_2_1_architecture.png)

### Giao diện Dashboard Đang Hoạt động (Mức S – 1.000.000 clicks, hiển thị `Asia/Ho_Chi_Minh`)
![Streamlit Dashboard](./reports/figures/img_4_1_dashboard_funnel.png)

---

## 2. Kết quả Thực nghiệm Nổi bật (Chạy mô phỏng đơn máy `local[*]`)

| Quy mô | Clicks | Order Items | Raw (JSON/CSV) | Clean Parquet (Snappy) | Doanh thu thuần F03 (Khớp GT 100%) | Base Proc | Opt Proc | Tăng tốc |
|---|---:|---:|---:|---:|---:|---:|---:|---:|
| **S (10%)** | 1.000.000 | 41.787 | 221,88 MB | 48,34 MB (`4.59x`) | `$4,941,708.77` | 4,37s | 2,29s | **1,91x** |
| **M (50%)** | 5.000.000 | 211.342 | 1.109,55 MB | 236,85 MB (`4.68x`) | `$24,107,168.92` | 6,00s | 2,04s | **2,94x** |
| **L (100%)** | 10.000.000 | 424.656 | 2.219,25 MB | 456,58 MB (`4.86x`) | `$48,224,271.67` | 13,03s | 3,12s | **4,18x** |

- **Trường hợp tối ưu không hiệu quả (Mức S):** Ép `repartition(256) + cache()` dùng 1 lần làm thời gian xử lý tăng lên **7,02s** (chậm hơn cả Baseline **4,37s**).
- **Streaming F05 (`100 ev/s` vs `300 ev/s`):** Throughput trung bình tăng từ `32,7 ev/s` lên `121,5 ev/s` (`p95 latency ~24–29s`, `dropped_by_watermark = 0`).
- **Kiểm thử Unit Test (`pytest`):** **6/6 PASSED** trên kịch bản 20 clicks & 7 order_items tính tay.

---

## 3. Cấu trúc Thư mục Dự án

```text
CS330_261IS33002_Nhom22_Project22/
├── configs/pipeline_config.yaml         # Cấu hình quy mô S/M/L, rule kiểm định, múi giờ UTC/UTC+7
├── data_sample/                         # Bộ dữ liệu mẫu 5.000 clicks + ground_truth.json + manifest.json
├── docker/ & docker-compose.yml         # Cụm HDFS (NameNode/DataNode) + Kafka KRaft + Spark + Dashboard
├── docs/
│   ├── assets/tlu_logo.png              # Logo Trường Đại học Thăng Long
│   └── diagrams/*.drawio                # 5 sơ đồ nguồn Draw.io (UseCase, Functional Tree, Arch, ERD, Activity)
├── generator/
│   ├── generate_data.py                 # Generator CLI theo lô NumPy, Skew 15%-1%, Sale 3x, tiêm lỗi
│   └── verify_generated.py              # Script đối chứng độc lập dữ liệu sinh với ground_truth.json
├── src/
│   ├── common/                          # config_loader.py, schemas.py, spark_session.py
│   ├── jobs/
│   │   ├── f01_ingest_clean.py          # F01: Làm sạch, Quarantine, Khử trùng & đọc ngược từ Parquet
│   │   ├── f02_f04_analytics.py         # F02 Funnel, F03 Net Revenue DECIMAL(18,2), F04 High-View Low-Buy
│   │   ├── f05_stream_producer.py       # Replay Stream Producer (>= 100 ev/s, Atomic File / Kafka)
│   │   ├── f05_structured_streaming.py  # F05: Window 5p (event_time), Watermark 10p, Checkpoint idempotent
│   │   └── benchmark_runner.py          # Benchmark S/M/L Trước/Sau/Phản tác dụng & Streaming + Explain Plans
│   ├── dashboard/app.py                 # Streamlit Dashboard 5 Tab (UTC -> Asia/Ho_Chi_Minh)
│   └── smoke_test.py                    # Kiểm tra nhanh PySpark & Parquet Round-trip
├── tests/test_pipeline_f01_f04.py       # 6 ca kiểm thử tự động pytest
├── scripts/
│   ├── build_drawio_diagrams.py         # Tạo 5 tệp .drawio & xuất PNG @2x
│   ├── capture_screenshots.py           # Chụp tự động CLI + 4 Tab Dashboard đang chạy
│   ├── generate_charts.py               # Vẽ 6 đồ thị benchmark & nghiệp vụ 300 DPI
│   ├── build_word_report.py             # Xuất Báo cáo Word (.docx) chuẩn 11 bước ĐH Thăng Long
│   ├── verify_docx.py                   # Kiểm chứng cấu trúc XML 11 bước của file .docx
│   ├── build_pptx_slides.py             # Xuất 14 Slide PowerPoint (.pptx) kèm Speaker Notes
│   └── run_all_demo.ps1                 # Script chạy toàn bộ pipeline trên data_sample
├── reports/
│   ├── BaoCao_CS330_261IS33002_Nhom22_Project22.docx
│   ├── Slide_ThuyetTrinh_CS330_261IS33002_Nhom22_Project22.pptx
│   ├── benchmark_results.json / benchmark_batch_sml.csv / benchmark_streaming.csv / explain_plans.txt
│   └── figures/                         # Toàn bộ sơ đồ Draw.io PNG, 6 đồ thị 300 DPI & 5 ảnh chụp thực tế
├── HUONG_DAN_DEMO_THUYET_TRINH_VAN_DAP.md
├── requirements.txt
└── README.md
```

---

## 4. Hướng dẫn Cài đặt & Chạy Nhanh (Local Mode)

### Khởi tạo môi trường (Windows PowerShell)
```powershell
cd E:\CS330_261IS33002_Nhom22_Project22
python -m venv .venv
.\.venv\Scripts\pip.exe install -r requirements.txt
```
*(Dự án yêu cầu Java 17 và thư mục `.hadoop/bin/winutils.exe` khi chạy PySpark trực tiếp trên Windows; đã được tự động cấu hình trong `src/common/spark_session.py`.)*

### Chạy Kiểm thử & Pipeline
```powershell
# 1. Chạy 6 Unit Test tự động trên bộ dữ liệu tính tay
.\.venv\Scripts\pytest.exe -v

# 2. Chạy Smoke Test PySpark + Parquet Round-trip
.\.venv\Scripts\python.exe -m src.smoke_test --mode local

# 3. Sinh dữ liệu & Chạy F01 -> F02-F04 trên Mức S (1.000.000 clicks)
.\.venv\Scripts\python.exe -m generator.generate_data --scale S --seed 42 --output data_generated/scale_S --batch-size 250000
.\.venv\Scripts\python.exe generator\verify_generated.py --input data_generated/scale_S
.\.venv\Scripts\python.exe -m src.jobs.f01_ingest_clean --input data_generated/scale_S --mode local
.\.venv\Scripts\python.exe -m src.jobs.f02_f04_analytics --mode local --ground-truth data_generated/scale_S/ground_truth.json

# 4. Mở Streamlit Dashboard
.\.venv\Scripts\streamlit.exe run src\dashboard\app.py
```

### Chạy F05 Streaming (Mở 2 Terminal song song)
```powershell
# Terminal 1 - Consumer:
.\.venv\Scripts\python.exe -m src.jobs.f05_structured_streaming --source file --mode local --reset-checkpoint --continuous

# Terminal 2 - Producer (100 event/s):
.\.venv\Scripts\python.exe -m src.jobs.f05_stream_producer --input data_sample --target file --rate 100 --max-events 3000
```

---

## 5. Chạy Cụm Docker Compose (HDFS + Kafka KRaft + Spark)
```powershell
docker compose up -d --build
docker exec cs330_spark_app python -m src.smoke_test --mode docker
docker exec cs330_spark_app python -m src.jobs.f01_ingest_clean --input /app/data_sample --mode docker
docker exec cs330_spark_app python -m src.jobs.f02_f04_analytics --mode docker --ground-truth /app/data_sample/ground_truth.json
```
- **HDFS NameNode UI:** http://localhost:9870
- **Streamlit Dashboard:** http://localhost:8501

---

## 6. Tái tạo Sơ đồ Draw.io, Báo cáo Word & Slide PPTX
```powershell
.\.venv\Scripts\python.exe scripts\build_drawio_diagrams.py
.\.venv\Scripts\python.exe scripts\generate_charts.py
.\.venv\Scripts\python.exe scripts\capture_screenshots.py
.\.venv\Scripts\python.exe scripts\build_word_report.py
.\.venv\Scripts\python.exe scripts\verify_docx.py
.\.venv\Scripts\python.exe scripts\build_pptx_slides.py
```
