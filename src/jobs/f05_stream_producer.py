"""
F05 Stream Producer (Replay CLI) - Phát lại sự kiện click theo tốc độ (events/sec).

Hỗ trợ 2 đích phát:
- 'file': Ghi file JSON theo từng micro-batch vào thư mục staging/ rồi dùng os.replace()
  chuyển nguyên tử sang input/ (đúng kỹ thuật lab Structured Streaming CS330, tránh Spark đọc file đang ghi dở).
- 'kafka': Gửi JSON vào Kafka topic (dùng khi chạy Docker stack).

Lưu ý: Sắp xếp luồng sự kiện theo ingest_time trước khi phát để các bản ghi có
ingest_time > event_time (2% late events) thực sự đến muộn sau các sự kiện có event_time mới hơn.
"""

import argparse
import json
import os
import shutil
import sys
import time
from pathlib import Path
from typing import List, Tuple

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp file script
_PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from src.common.config_loader import PROJECT_ROOT, load_config


def load_sorted_click_events(input_dir: Path, max_events: int) -> List[Tuple[str, str]]:
    """Đọc các dòng JSON từ clicks/part-*.jsonl và sắp xếp theo ingest_time để mô phỏng dòng thời gian thực."""
    clicks_dir = input_dir / "clicks"
    records: List[Tuple[str, str]] = []
    for fpath in sorted(clicks_dir.glob("part-*.jsonl")):
        with fpath.open("r", encoding="utf-8") as f:
            for line in f:
                raw = line.strip()
                if not raw:
                    continue
                obj = json.loads(raw)
                records.append((obj.get("ingest_time") or "", raw))
                if max_events > 0 and len(records) >= max_events:
                    break
        if max_events > 0 and len(records) >= max_events:
            break

    # Sắp xếp theo thời điểm hệ thống nhận bản tin (ingest_time)
    records.sort(key=lambda x: x[0])
    return records


def replay_to_file_stream(
    records: List[Tuple[str, str]],
    stream_dir: Path,
    rate: float,
    tick_sec: float = 0.5,
    reset: bool = True,
) -> dict:
    """Phát lại vào File Stream qua staging -> os.replace() với tốc độ kiểm soát (events/sec)."""
    input_dir = stream_dir / "input"
    staging_dir = stream_dir / "staging"
    if reset:
        if input_dir.exists():
            shutil.rmtree(input_dir)
        if staging_dir.exists():
            shutil.rmtree(staging_dir)
    input_dir.mkdir(parents=True, exist_ok=True)
    staging_dir.mkdir(parents=True, exist_ok=True)

    chunk_size = max(1, int(round(rate * tick_sec)))
    total = len(records)
    sent = 0
    files_written = 0
    t0 = time.perf_counter()

    idx = 0
    while idx < total:
        batch_rows = records[idx : idx + chunk_size]
        idx += len(batch_rows)
        files_written += 1
        fname = f"batch_{files_written:05d}.json"
        tmp_path = staging_dir / fname
        dst_path = input_dir / fname

        with tmp_path.open("w", encoding="utf-8") as f:
            f.write("\n".join(r[1] for r in batch_rows) + "\n")
        os.replace(tmp_path, dst_path)
        sent += len(batch_rows)

        # Điều tiết tốc độ phát theo elapsed wall-clock
        expected_elapsed = sent / max(1.0, rate)
        actual_elapsed = time.perf_counter() - t0
        if expected_elapsed > actual_elapsed:
            time.sleep(expected_elapsed - actual_elapsed)

    duration = round(time.perf_counter() - t0, 3)
    return {
        "target": "file",
        "events_sent": sent,
        "files_written": files_written,
        "target_rate_eps": rate,
        "actual_rate_eps": round(sent / max(0.001, duration), 2),
        "duration_sec": duration,
        "stream_input_dir": str(input_dir),
    }


def replay_to_kafka(
    records: List[Tuple[str, str]],
    bootstrap: str,
    topic: str,
    rate: float,
) -> dict:
    """Phát lại sự kiện vào Kafka topic với tốc độ rate (events/sec)."""
    from kafka import KafkaProducer

    producer = KafkaProducer(
        bootstrap_servers=bootstrap,
        value_serializer=lambda v: v.encode("utf-8"),
        linger_ms=20,
        batch_size=32768,
    )
    sent = 0
    t0 = time.perf_counter()
    try:
        for _, raw_json in records:
            producer.send(topic, value=raw_json)
            sent += 1
            if sent % max(1, int(rate / 5)) == 0:
                expected_elapsed = sent / max(1.0, rate)
                actual_elapsed = time.perf_counter() - t0
                if expected_elapsed > actual_elapsed:
                    time.sleep(expected_elapsed - actual_elapsed)
        producer.flush()
    finally:
        producer.close()

    duration = round(time.perf_counter() - t0, 3)
    return {
        "target": "kafka",
        "topic": topic,
        "events_sent": sent,
        "target_rate_eps": rate,
        "actual_rate_eps": round(sent / max(0.001, duration), 2),
        "duration_sec": duration,
    }


def main() -> None:
    cfg = load_config()
    parser = argparse.ArgumentParser(description="F05 Stream Producer (Replay CLI)")
    parser.add_argument("--input", type=str, default="data_sample", help="Thu muc du lieu nguon")
    parser.add_argument("--target", choices=["file", "kafka"], default="file")
    parser.add_argument("--rate", type=float, default=100.0, help="Toc do phat (events/sec)")
    parser.add_argument("--max-events", type=int, default=3000, help="So su kien toi da (0 = tat ca)")
    parser.add_argument("--stream-dir", type=str, default="data_lake/stream_buffer", help="Thu muc dem File Stream")
    parser.add_argument("--tick-sec", type=float, default=0.5, help="Chu ky tao file khi target=file")
    parser.add_argument("--no-reset", action="store_true", help="Khong xoa thu muc input cu")
    args = parser.parse_args()

    in_path = Path(args.input)
    if not in_path.is_absolute():
        in_path = PROJECT_ROOT / in_path

    records = load_sorted_click_events(in_path, max_events=args.max_events)
    if args.target == "file":
        s_dir = Path(args.stream_dir)
        if not s_dir.is_absolute():
            s_dir = PROJECT_ROOT / s_dir
        res = replay_to_file_stream(records, s_dir, rate=args.rate, tick_sec=args.tick_sec, reset=not args.no_reset)
    else:
        bootstrap = os.getenv("KAFKA_BOOTSTRAP_SERVERS", cfg["kafka"]["external_bootstrap"])
        res = replay_to_kafka(records, bootstrap=bootstrap, topic=cfg["kafka"]["topic_clicks"], rate=args.rate)

    print("============================================================")
    print(f"F05 PRODUCER COMPLETED | {json.dumps(res, ensure_ascii=False)}")
    print("============================================================")


if __name__ == "__main__":
    main()
