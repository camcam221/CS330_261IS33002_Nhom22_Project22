# Cẩm nang Vận hành, Demo, Thuyết trình & Trả lời Vấn đáp
**Học phần:** CS330 – Dữ liệu lớn (Big Data) | **Lớp học phần:** `261IS33002` | **Nhóm:** 22 | **Đề tài 22:** Phân tích hành vi mua sắm đa kênh

---

## PHẦN 1: TÓM TẮT LUỒNG CHẠY & VAI TRÒ TỪNG FILE TRONG 5 PHÚT

Đường ống xử lý (Data Pipeline) đi theo đúng 4 tầng dữ liệu chuẩn kiến trúc Data Lake:

1. **Sinh dữ liệu & Tạo Ground Truth (`generator/generate_data.py`, `generator/verify_generated.py`)**:
   - Đọc cấu hình từ `configs/pipeline_config.yaml`.
   - Sinh theo lô (batch) bằng NumPy có `--seed` cố định nên chạy lại ra kết quả y hệt.
   - Tạo ra 3 bảng nguồn: `products/products.csv`, `clicks/part-*.jsonl`, `order_items/part-*.csv`, cùng 2 tệp đối chứng độc lập `ground_truth.json` (tính tổng doanh thu thuần bằng **cents nguyên** tránh sai số float) và `manifest.json`.
   - Lưu ý: Có sẵn `data_sample/` (5.000 clicks, tracked trên Git) để demo nhanh; còn `data_generated/scale_{S,M,L}` (1M, 5M, 10M clicks) nằm trong `.gitignore` vì dung lượng lớn (~3.5 GB).
2. **F01 – Thu nhận, Làm sạch, Cách ly Quarantine & Khử trùng (`src/jobs/f01_ingest_clean.py`)**:
   - Đọc Raw với `StructType` tường minh (`src/common/schemas.py`) ở chế độ `PERMISSIVE` (cột `_corrupt_record`) tránh quét 2 lần như `inferSchema`.
   - Kiểm tra lỗi **TRƯỚC** (null, sai timestamp UTC, sai miền giá trị, sai khóa ngoại `product_id` dùng `F.broadcast(product)`) → đưa vào `data_lake/quarantine/` kèm cột `error_reason`.
   - Khử trùng **SAU** bằng `Window.partitionBy(key).orderBy(ingest_ts.asc())` (`rn == 1` giữ lại vào `data_lake/clean/`, `rn > 1` đếm thành Duplicate).
   - Chia lại phân vùng theo ngày (`repartition("event_date")`) trước khi `partitionBy("event_date").parquet(...)` nén Snappy để mỗi ngày chỉ có 1–2 tệp (chống Small File Problem).
   - **Bắt buộc đọc ngược lại** từ Parquet vừa ghi để kiểm tra định luật bảo toàn: `Tổng Raw = Clean + Quarantine + Duplicate`.
3. **F02 – F04 – Phân tích Batch (`src/jobs/f02_f04_analytics.py`)**:
   - Bắt buộc đọc từ `data_lake/clean/` (KHÔNG đọc từ Raw).
   - **F02**: Gom nhóm 1 lần theo `session_id`, dùng Spark SQL Higher-Order Functions (`filter`, `array_min`) đảm bảo `t_view <= t_cart <= t_purchase` và không đếm trùng `purchase` trong cùng 1 phiên.
   - **F03**: Chỉ dòng `status == 'completed'` mới cộng dương `CAST(ROUND(unit_price,2) AS DECIMAL(18,2)) * qty`; đơn `cancelled` và `refunded` = `0.00`. Đối chứng khớp **100.00%** từng kênh, từng ngành hàng và tổng với `ground_truth.json`.
   - **F04**: Xếp hạng sản phẩm có `view_sessions >= 100` theo `conversion_rate` tăng dần kèm phân rã `channel × device`.
4. **F05 – Streaming Near Real-Time & Dashboard (`f05_stream_producer.py`, `f05_structured_streaming.py`, `src/dashboard/app.py`)**:
   - Producer sắp các dòng click theo `ingest_time` để các bản ghi trễ (`ingest_time > event_time`) thực sự tới sau, rồi ghi nguyên tử bằng `staging/ -> os.replace()` (tránh Spark đọc file dở dang) hoặc đẩy vào Kafka topic `click_events`.
   - Structured Streaming dùng `.withWatermark("event_ts", "10 minutes")`, `.dropDuplicates(["event_id", "event_ts"])`, gom cửa sổ 5 phút theo `event_time` và lưu `checkpointLocation`. Hàm `foreachBatch` hợp nhất theo khóa `(window_start_utc, window_end_utc, channel)` đảm bảo **khởi động lại từ checkpoint không nhân đôi số liệu**.
   - Streamlit Dashboard đọc `data_lake/serving/`, chuyển mốc hiển thị sang `Asia/Ho_Chi_Minh (UTC+7)` kèm bộ lọc **Khoảng thời gian** & **Kênh**.
5. **Kiểm thử, Benchmark, Sơ đồ & Báo cáo**:
   - `tests/test_pipeline_f01_f04.py`: 6 Unit Test trên ~20 dòng tính tay (`pytest -v` -> 6/6 PASSED).
   - `src/jobs/benchmark_runner.py`: Đo S/M/L (3 lần lặp/cấu hình, median, tách init & processing), Trước vs Sau tối ưu, Trường hợp phản tác dụng (`repartition(256) + cache()`), và Streaming 100 vs 300 ev/s.
   - `docs/diagrams/*.drawio`: 5 tệp sơ đồ Draw.io chuẩn XML mở/chỉnh sửa được trên `https://app.diagrams.net`.
   - `reports/BaoCao_CS330_261IS33002_Nhom22_Project22.docx` & `Slide_ThuyetTrinh_CS330_261IS33002_Nhom22_Project22.pptx`.

---

## PHẦN 2: BẢNG CÂU LỆNH CHẠY NHANH (CHEAT SHEET)

Mở PowerShell tại thư mục gốc `E:\CS330_261IS33002_Nhom22_Project22`:

### 1. Chạy Kiểm thử & Kiểm chứng nhanh (Nên chạy đầu tiên khi chấm bài)
```powershell
# Chạy 6 Unit Test tự động trên bộ 20 dòng tính tay
.\.venv\Scripts\pytest.exe -v

# Chạy Smoke Test kiểm tra Spark + Parquet Round-trip trên Windows
.\.venv\Scripts\python.exe -m src.smoke_test --mode local
```

### 2. Mở Dashboard Trực tiếp (Đang có sẵn dữ liệu Mức S – 1.000.000 clicks trong data_lake/)
```powershell
.\.venv\Scripts\streamlit.exe run src\dashboard\app.py
```
*(Nếu muốn chạy lại toàn bộ Pipeline trên `data_sample` 5.000 clicks mất ~15 giây, dùng script `.\scripts\run_all_demo.ps1`, hoặc chạy riêng cho Mức S/M/L như bên dưới)*

### 3. Chạy Pipeline trên quy mô S (1M) / M (5M) / L (10M)
```powershell
# B1. (Nếu chưa có dữ liệu) Sinh Mức S (1.000.000 clicks)
.\.venv\Scripts\python.exe -m generator.generate_data --scale S --seed 42 --output data_generated/scale_S --batch-size 250000

# B2. Kiểm chứng độc lập tệp nguồn vs ground_truth.json
.\.venv\Scripts\python.exe generator\verify_generated.py --input data_generated/scale_S

# B3. Chạy F01 (Làm sạch, Cách ly lỗi & Khử trùng -> ghi Parquet)
.\.venv\Scripts\python.exe -m src.jobs.f01_ingest_clean --input data_generated/scale_S --mode local

# B4. Chạy F02-F04 (Đọc lại từ Clean Parquet & đối chứng 100% Ground Truth)
.\.venv\Scripts\python.exe -m src.jobs.f02_f04_analytics --mode local --ground-truth data_generated/scale_S/ground_truth.json --min-view-sessions 100
```

### 4. Demo Live Streaming F05 (Mở 2 cửa sổ PowerShell song song)
```powershell
# Cửa sổ 1 (Consumer - Spark Structured Streaming nghe liên tục)
.\.venv\Scripts\python.exe -m src.jobs.f05_structured_streaming --source file --mode local --reset-checkpoint --continuous

# Cửa sổ 2 (Producer - Phát 100 event/s mô phỏng dữ liệu đến muộn 2%)
.\.venv\Scripts\python.exe -m src.jobs.f05_stream_producer --input data_sample --target file --rate 100 --max-events 2000
```
*(Sau khi phát xong, nhấn Refresh trên Dashboard Tab 4 để thấy biểu đồ cửa sổ 5 phút tự động nhảy số liệu mới!)*

### 5. Chạy chế độ Docker Stack thật (HDFS NameNode/DataNode + Kafka KRaft + Spark)
```powershell
# Khởi động cụm container (yêu cầu đã bật Docker Desktop)
docker compose up -d --build

# Kiểm tra Spark + HDFS + Kafka topic
docker exec cs330_spark_app python -m src.smoke_test --mode docker

# Chạy F01 & F02-F04 lưu trữ thật trên hdfs://namenode:9000/cs330/project22/
docker exec cs330_spark_app python -m src.jobs.f01_ingest_clean --input /app/data_sample --mode docker
docker exec cs330_spark_app python -m src.jobs.f02_f04_analytics --mode docker --ground-truth /app/data_sample/ground_truth.json
```

### 6. Tạo lại Sơ đồ Draw.io, Đồ thị, Báo cáo Word & Slide PPTX
```powershell
.\.venv\Scripts\python.exe scripts\build_drawio_diagrams.py
.\.venv\Scripts\python.exe scripts\generate_charts.py
.\.venv\Scripts\python.exe scripts\build_word_report.py
.\.venv\Scripts\python.exe scripts\verify_docx.py
.\.venv\Scripts\python.exe scripts\build_pptx_slides.py
```

---

## PHẦN 3: KỊCH BẢN THUYẾT TRÌNH (10 – 12 PHÚT) & LIVE DEMO

- **Phút 0:00 – 1:30 (Slide 1–3 | Mở bài & 5V)**:
  - Giới thiệu đề tài 22 giải quyết 3 câu hỏi cho Kinh doanh & Marketing mà không xây web bán hàng.
  - Đọc nhanh 5V bằng số liệu thực tế: **10M clicks (2,17 GB Raw)**, **>= 100 ev/s + 2% late events**, **3 định dạng (JSONL + CSV)**, **1% dup + 1% missing product_id + Quarantine**.
- **Phút 1:30 – 4:00 (Slide 4–6 | Kiến trúc, ERD & F01)**:
  - Trỏ vào sơ đồ Draw.io Kiến trúc (`Slide 4`): Nhấn mạnh quy tắc phân tầng **Raw → Clean/Quarantine → Serving** và **bắt buộc đọc ngược lại từ kho Clean Parquet**.
  - Trỏ vào Activity Diagram (`Slide 6`): Nhấn mạnh thứ tự **Kiểm tra lỗi trước → Khử trùng sau** để đạt bất biến `Tổng = Clean + Quarantine + Dup`.
- **Phút 4:00 – 6:30 (Slide 7–8 | F02–F05)**:
  - F02: 1 lần shuffle + Higher-Order Function (`filter`/`array_min`) đảm bảo `t_view <= t_cart <= t_purchase`.
  - F03: `DECIMAL(18,2)` tránh sai số `float` → khớp 100.00% `$48,224,271.67` ở Mức L.
  - F05: Event-time Window 5 phút + Watermark 10 phút đón 2% late events + Checkpoint idempotent.
- **Phút 6:30 – 9:30 (Slide 9–12 | Thực nghiệm S/M/L & Tối ưu phản tác dụng)**:
  - Chiếu bảng `Slide 10`: Nén Snappy Parquet giảm **4,86 lần** dung lượng (2.17 GB → 456.6 MB), truy vấn nhanh hơn **4,18 lần** (13.03s → 3.12s).
  - Nhấn mạnh `Slide 11` (**điểm cộng lớn**): Chứng minh `repartition(256) + cache()` dùng 1 lần làm chậm vọt lên **7.02s** (chậm hơn cả Baseline 4.37s).
- **Phút 9:30 – 12:00 (Slide 13–14 | Live Demo trên máy)**:
  1. Mở sẵn trình duyệt tại `http://localhost:8501` đang hiển thị Dashboard Mức S (1M clicks). Lướt 5 Tab, thử bấm bỏ chọn 1 kênh ở Sidebar cho thầy thấy KPI + Phễu + Doanh thu cập nhật tức thì.
  2. Chuyển sang PowerShell, chạy `.\.venv\Scripts\pytest.exe -v` (hoặc mở `reports\explain_plans.txt` chỉ dòng `PartitionFilters` và `BroadcastHashJoin`) để chứng minh code thật chạy 100%.

---

## PHẦN 4: XỬ LÝ SỰ CỐ THƯỜNG GẶP & CÁC MẸO (TRICKS) GHI ĐIỂM

### A. Xử lý nhanh khi gặp lỗi
1. **Lỗi `ModuleNotFoundError: No module named 'src'`**: Đã tự động xử lý ở đầu mọi file bằng `sys.path.insert(0, str(_PROJECT_ROOT))`. Nếu mở terminal khác, nhớ đứng đúng tại `E:\CS330_261IS33002_Nhom22_Project22` và gọi Python trong `.\.venv\Scripts\python.exe`.
2. **Lỗi `Port 8501 is already in use` khi bật Streamlit**: Chạy với cổng khác: `.\.venv\Scripts\streamlit.exe run src\dashboard\app.py --server.port 8502`.
3. **Lỗi thiếu `HADOOP_HOME` / `winutils.exe` trên máy khác**: Đảm bảo sao chép luôn thư mục `.hadoop/bin/winutils.exe` hoặc dùng Docker Compose. Code trong `src/common/spark_session.py` đã tự tìm `.hadoop` và Java 17 thật (tránh lỗi ngoặc `(x86)` trong `javapath`).
4. **Streaming không đọc lại batch cũ khi test lại**: Thêm cờ `--reset-checkpoint` vào `f05_structured_streaming.py` hoặc xóa thư mục `data_lake/checkpoints/f05_clicks_5m`.

### B. Tricks ăn điểm tuyệt đối khi bảo vệ
- **Mở file `.drawio` trước mặt thầy**: Vào `https://app.diagrams.net` kéo 1 file trong `docs/diagrams/*.drawio` vào để thầy thấy sơ đồ là nguồn vẽ Draw.io thật 100%, chỉnh sửa trực tiếp từng khối được.
- **Show bằng chứng vật lý Spark Optimizer (`reports/explain_plans.txt`)**: Trong phần `AFTER OPTIMIZATION`, chỉ thẳng cho giảng viên 2 từ khóa **`PartitionFilters: [(event_date >= 2026-02-01)...]`** (chứng minh Partition Pruning chỉ đọc 30/90 thư mục) và **`BroadcastHashJoin`** (trái ngược với **`SortMergeJoin`** ở phần `BEFORE OPTIMIZATION`).
- **Mở Dashboard ngay với dữ liệu 1.000.000 dòng**: Thư mục `data_lake/serving` đang lưu sẵn kết quả chạy thật của **Scale S (1M clicks)** → chỉ mất 3 giây chạy Streamlit là hiện lên biểu đồ 3 đỉnh Sale cực đẹp và bảng F04 đầy đủ (>1.000 sản phẩm >=100 views), thay vì trống trơn ở bảng F04 như bộ `data_sample` 5k dòng.

---

## PHẦN 5: 15 CÂU HỎI GIẢNG VIÊN HAY XOÁY KHI VẤN ĐÁP & CÁCH TRẢ LỜI CHUẨN

1. **Hỏi: Vì sao bài toán của em được coi là Big Data? 5V thể hiện ở chỗ nào?**
   - *Trả lời:* Dẫn cụ thể từ thực nghiệm: Volume đạt 10 triệu clicks + 424.656 dòng đơn (~2,17 GB JSON/CSV) tại quy mô L; Velocity phát luồng >= 100 ev/s (đo tới 300 ev/s) kèm 2% sự kiện trễ; Variety gồm JSON Lines bán cấu trúc + CSV; Veracity chứa lỗi null product_id (1%), trùng lặp (1%), sai FK (~0,2%), đơn cancelled/refunded; Value giúp marketing tối ưu phễu từng kênh và quản lý sản phẩm xem nhiều mua ít.
2. **Hỏi: Tại sao lại dùng Parquet + Snappy thay cho CSV/JSON? Dung lượng giảm bao nhiêu?**
   - *Trả lời:* Parquet là định dạng lưu trữ hướng cột (columnar), hỗ trợ bỏ qua cột không dùng (Column Projection), thống kê min/max từng row-group (Predicate Pushdown) và nén từng cột đồng nhất rất hiệu quả với Snappy. Thực nghiệm trên Mức L giảm từ **2.219,25 MB xuống 456,58 MB (gấp 4,86 lần)**.
3. **Hỏi: Đọc lại dữ liệu từ kho Clean Parquet có ý nghĩa gì? Nếu nối luôn F01-F04 thành 1 script RAM thì sao?**
   - *Trả lời:* Đọc lại từ HDFS/Parquet chứng minh Pipeline có tính **bền vững (Persistence) & tách rời tầng (Decoupling)**: nếu F02–F04 gặp sự cố hay cần chạy lại KPI mới chỉ cần đọc tầng Clean, không phải parse lại hàng GB Raw JSON và chạy lại F01; đồng thời tận dụng **Partition Pruning theo ngày** của Parquet.
4. **Hỏi: Small File Problem trên HDFS là gì? Nhóm xử lý ra sao?**
   - *Trả lời:* Mỗi file trên HDFS tiêu tốn ~150 bytes metadata trên RAM của **NameNode**. Nếu 36 partition Spark ghi vào 90 thư mục ngày, sẽ sinh `36 × 90 = 3.240` file nhỏ gây phình RAM NameNode và chậm lúc mở file. Nhóm dùng `df.repartition("event_date")` trước `.partitionBy("event_date").parquet(...)` để gom dữ liệu cùng ngày về 1–2 file Snappy Parquet kích thước tối ưu.
5. **Hỏi: Lazy Evaluation và DAG trong Spark hoạt động như thế nào trong code của em?**
   - *Trả lời:* Toàn bộ `.withColumn()`, `.filter()`, `.join()`, `.groupBy()` chỉ dựng bản đồ thực thi **DAG** trong Catalyst Optimizer (chưa xử lý dòng nào). Chỉ khi gặp Action như `.count()` hoặc `.write.parquet()`, Spark mới tối ưu hóa (gộp filter, đẩy predicate xuống Parquet) rồi chia thành các Stage theo ranh giới Shuffle để chạy song song.
6. **Hỏi: Narrow Transformation khác Wide Transformation (Shuffle) ở đâu? Trong F01–F04 chỗ nào gây Shuffle?**
   - *Trả lời:* Narrow (`filter`, `withColumn`, `map`) mỗi partition đầu vào chỉ đổ sang đúng 1 partition đầu ra, không qua mạng. Wide (`Window.partitionBy`, `groupBy`, `repartition`, `SortMergeJoin`) bắt buộc trao đổi dữ liệu qua mạng/đĩa giữa các Executor. Trong bài của em: `Window.partitionBy("event_id")` ở F01, `groupBy("session_id")` ở F02, và `groupBy("product_id", "session_id", ...)` ở F04 là Wide Transformation.
7. **Hỏi: Tại sao kiểm tra bảng Product em lại dùng Broadcast Join? Khi nào Broadcast Join gây lỗi?**
   - *Trả lời:* Vì bảng `products` chỉ có 10.000 dòng (< 1 MB), nhỏ hơn rất nhiều ngưỡng mặc định 10 MB của Spark (`autoBroadcastJoinThreshold`), nên dùng `F.broadcast()` sao chép bảng nhỏ xuống từng Worker để join cục bộ với 10 triệu clicks mà không cần Shuffle bảng clicks. Nhưng nếu broadcast nhầm bảng lớn hàng trăm MB/vài GB sẽ gây tràn bộ nhớ **OOM (Out Of Memory)** ở Driver/Executor.
8. **Hỏi: Giải thích vì sao cấu hình "tối ưu" `repartition(256) + cache()` ở mức S lại chậm hơn cả khi không tối ưu?**
   - *Trả lời:* Thực nghiệm đo trên Mức S (lọc 30 ngày): Tối ưu chuẩn mất **2.29s**, Baseline thô mất **4.37s**, nhưng `.repartition(256).cache()` vọt lên **7.02s**. Vì tập 30 ngày sau nén chỉ nhỏ (~15 MB), việc ép `repartition(256)` kích hoạt 1 đợt Full Shuffle thừa thãi chia nhỏ thành 256 task (chi phí lập lịch & quản lý task vượt thời gian tính), cộng thêm `.cache()` tốn công serialize dữ liệu lên RAM cho một truy vấn chỉ đọc đúng 1 lần rồi bỏ.
9. **Hỏi: Vì sao trong F01 phải lọc Quarantine TRƯỚC khi khử trùng Duplicate?**
   - *Trả lời:* Để bảo đảm 100% bất biến tập hợp rời nhau: `Tổng đầu vào = Hợp lệ (Clean) + Lỗi (Quarantine) + Trùng lặp (Duplicate)`. Nếu khử trùng trước, một bản ghi hỏng cú pháp hoặc trùng ID với bản ghi lỗi có thể bị đếm chéo sang tập khác hoặc làm mất vết lý do lỗi trong Quarantine.
10. **Hỏi: F02 chống đếm trùng `purchase` và sai thứ tự thời gian (`cart` trước `view`) bằng cách nào?**
    - *Trả lời:* Sau `groupBy("session_id")`, em thu thập mảng các thời điểm `cart` và `purchase` rồi dùng Higher-Order Functions của Spark SQL: `t2_cart = array_min(filter(cart_ts_arr, x -> x >= t1_view))` và `t3_buy = array_min(filter(buy_ts_arr, x -> x >= t2_cart))`. Mỗi phiên chỉ cho ra cờ nhị phân `has_purchase` ∈ {0, 1}, vừa kiểm tra chặt `t_view <= t_cart <= t_purchase` vừa không bao giờ đếm 2 lần nếu khách mua 2 lượt trong cùng 1 phiên.
11. **Hỏi: Làm sao đảm bảo Doanh thu thuần F03 khớp 100% tới từng xu (`$48,224,271.67`) ở Mức L?**
    - *Trả lời:* Hai yếu tố: (1) Trong `generate_data.py`, Ground Truth cộng tiền bằng đơn vị số nguyên **cents** (`int`); (2) Trong PySpark F03, em ép `CAST(ROUND(unit_price, 2) AS DECIMAL(18, 2)) * CAST(qty AS DECIMAL(18, 2))` trước khi `SUM` thay vì dùng kiểu `DOUBLE` (vốn hay bị sai số nhị phân IEEE-754 kiểu `.00000001` khi cộng hàng trăm nghìn dòng).
12. **Hỏi: Phân biệt `event_time` và `ingest_time`? Cơ chế Watermark 10 phút trong F05 xử lý 2% dữ liệu đến muộn ra sao?**
    - *Trả lời:* `event_time` là lúc người dùng thật sự click trên ứng dụng (dùng để gom cửa sổ 5 phút); `ingest_time` là lúc server nhận được bản tin. Watermark được tính động là `W = max(event_time đã thấy) - 10 phút`. Mọi bản ghi trễ nhưng có `event_time >= W` vẫn được cộng bổ sung vào cửa sổ cũ tương ứng; còn các cửa sổ cũ hơn `W` sẽ được đóng và giải phóng RAM State để tránh OOM khi stream chạy dài ngày.
13. **Hỏi: Nếu F05 Streaming đang chạy bị tắt đột ngột và bật lại cùng thư mục input/Kafka, tại sao số click không bị nhân đôi?**
    - *Trả lời:* Nhờ kết hợp **2 lớp**: (1) `checkpointLocation` lưu lại chính xác offset/tệp nào đã xử lý xong và trạng thái watermark/dedup state trước khi crash; (2) Sink `foreachBatch` đọc-cập nhật bảng Parquet `f05_stream_clicks_5m` theo khóa duy nhất `(window_start_utc, window_end_utc, channel)` (idempotent upsert), nên dù micro-batch cuối có được replay lại vẫn cho đúng giá trị cũ.
14. **Hỏi: Tại sao trong Streaming Benchmark 300 ev/s thì throughput xử lý lại cao hơn hẳn 100 ev/s?**
    - *Trả lời:* Mỗi micro-batch gọi `foreachBatch` ghi đè Parquet lên đĩa cục bộ Windows chịu một chi phí cố định (overhead ~22 giây cho I/O & khởi tạo task). Khi tốc độ đầu vào tăng lên 300 ev/s, mỗi micro-batch gom được lượng dòng lớn hơn (max backlog đạt 3.708 dòng thay vì 1.238 dòng ở 100 ev/s), nên chi phí cố định này được chia đều cho nhiều bản ghi hơn, làm throughput tăng từ 32,7 lên 121,5 ev/s.
15. **Hỏi: Tại sao mọi timestamp lưu trữ đều để UTC, còn khi lên Dashboard lại chuyển sang `Asia/Ho_Chi_Minh`?**
    - *Trả lời:* Lưu chuẩn UTC giúp toàn bộ hệ thống phân tán và phép `join` / `window` giữa dữ liệu nhiều khu vực không bao giờ bị lỗi lệch múi giờ hay giờ mùa hè (DST); chỉ ở bước trình bày cuối (`f02_f04_analytics`, `f05_structured_streaming` & Dashboard) mới dùng `F.from_utc_timestamp(..., "Asia/Ho_Chi_Minh")` đổi sang UTC+7 cho quản lý kinh doanh tại Việt Nam đọc đúng ngày giao dịch.
