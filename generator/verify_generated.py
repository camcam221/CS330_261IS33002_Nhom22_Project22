"""
Script kiểm tra độc lập dữ liệu sinh ra (không dùng chung bộ đếm với generator).
Đọc trực tiếp từ products.csv, clicks/*.jsonl, order_items/*.csv để đối chứng với ground_truth.json.
"""

import argparse
import csv
import json
import sys
from collections import Counter
from datetime import datetime
from pathlib import Path

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp `python generator/verify_generated.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

from src.common.config_loader import PROJECT_ROOT, load_config


def _parse_iso_utc(ts_str: str) -> datetime:
    return datetime.strptime(ts_str, "%Y-%m-%dT%H:%M:%SZ")


def verify_dataset(dataset_dir: Path) -> None:
    cfg = load_config()
    valid_event_types = set(cfg["domain_rules"]["event_types"])
    valid_statuses = set(cfg["domain_rules"]["order_statuses"])

    gt_path = dataset_dir / "ground_truth.json"
    mf_path = dataset_dir / "manifest.json"
    prod_path = dataset_dir / "products" / "products.csv"

    assert gt_path.exists(), f"Thieu {gt_path}"
    assert mf_path.exists(), f"Thieu {mf_path}"
    assert prod_path.exists(), f"Thieu {prod_path}"

    gt = json.loads(gt_path.read_text(encoding="utf-8"))

    # 1. Đọc catalog sản phẩm
    catalog = {}
    with prod_path.open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            catalog[row["product_id"]] = (row["category"], int(round(float(row["list_price"]) * 100)))

    # 2. Quét toàn bộ clicks JSONL
    seen_event_ids = set()
    c_total = 0
    c_clean = 0
    c_dup = 0
    c_quarantine = Counter()
    late_gt_60s = 0
    view_counts = Counter()
    total_clean_views = 0

    for click_file in sorted((dataset_dir / "clicks").glob("part-*.jsonl")):
        with click_file.open("r", encoding="utf-8") as f:
            for line in f:
                line = line.strip()
                if not line:
                    continue
                c_total += 1
                rec = json.loads(line)
                eid = rec.get("event_id")
                etype = rec.get("event_type")
                pid = rec.get("product_id")

                # Kiểm tra lỗi Quarantine trước (tương đồng F01)
                if pid is None or pid == "":
                    c_quarantine["missing_product_id"] += 1
                    continue
                if etype not in valid_event_types:
                    c_quarantine["invalid_event_type"] += 1
                    continue
                if pid not in catalog:
                    c_quarantine["unknown_product_id"] += 1
                    continue

                if eid in seen_event_ids:
                    c_dup += 1
                    continue
                seen_event_ids.add(eid)
                c_clean += 1

                ev_dt = _parse_iso_utc(rec["event_time"])
                ing_dt = _parse_iso_utc(rec["ingest_time"])
                if (ing_dt - ev_dt).total_seconds() > 60:
                    late_gt_60s += 1
                if etype == "view":
                    total_clean_views += 1
                    view_counts[pid] += 1

    # 3. Quét toàn bộ order_items CSV
    seen_order_keys = set()
    o_total = 0
    o_clean = 0
    o_dup = 0
    o_quarantine = Counter()
    rev_cents = 0
    price_diff_count = 0

    for order_file in sorted((dataset_dir / "order_items").glob("part-*.csv")):
        with order_file.open("r", encoding="utf-8") as f:
            for row in csv.DictReader(f):
                o_total += 1
                oid = row["order_id"]
                lid = int(row["line_id"])
                pid = row["product_id"]
                qty = int(row["qty"])
                unit_cents = int(round(float(row["unit_price"]) * 100))
                status = row["status"]

                if qty <= 0 or unit_cents <= 0:
                    o_quarantine["invalid_qty_or_price"] += 1
                    continue
                if status not in valid_statuses:
                    o_quarantine["invalid_status"] += 1
                    continue
                if pid not in catalog:
                    o_quarantine["unknown_product_id"] += 1
                    continue

                key = (oid, lid)
                if key in seen_order_keys:
                    o_dup += 1
                    continue
                seen_order_keys.add(key)
                o_clean += 1

                if unit_cents != catalog[pid][1]:
                    price_diff_count += 1
                if status == "completed":
                    rev_cents += unit_cents * qty

    # 4. Đối chứng 100% với ground_truth.json
    assert c_total == gt["clicks"]["total_raw"], f"click total mismatch: {c_total} vs {gt['clicks']['total_raw']}"
    assert c_clean == gt["clicks"]["clean"], f"click clean mismatch: {c_clean} vs {gt['clicks']['clean']}"
    assert c_dup == gt["clicks"]["duplicate"], f"click dup mismatch: {c_dup} vs {gt['clicks']['duplicate']}"
    assert sum(c_quarantine.values()) == gt["clicks"]["quarantine_total"]
    assert late_gt_60s == gt["clicks"]["late_events_gt_60s"]

    assert o_total == gt["order_items"]["total_raw"]
    assert o_clean == gt["order_items"]["clean"]
    assert o_dup == gt["order_items"]["duplicate"]
    assert sum(o_quarantine.values()) == gt["order_items"]["quarantine_total"]
    assert rev_cents == gt["net_revenue"]["completed_total_cents"], (
        f"Revenue cents mismatch: {rev_cents} vs {gt['net_revenue']['completed_total_cents']}"
    )
    assert price_diff_count == o_clean, "Co dong unit_price bang dung list_price!"

    n_hot = gt["skew_and_sale_verification"]["hot_products_count"]
    hot_pids = {f"P{i + 1:05d}" for i in range(n_hot)}
    actual_hot_views = sum(view_counts[p] for p in hot_pids)

    print("============================================================")
    print(f"[VERIFIED] Dataset: {dataset_dir}")
    print(f"  Clicks: {c_total:,} = {c_clean:,} clean + {sum(c_quarantine.values()):,} quarantine + {c_dup:,} dup")
    print(f"  Late events (>60s): {late_gt_60s:,} ({late_gt_60s / max(1, c_clean) * 100:.2f}% clean)")
    print(f"  Orders: {o_total:,} = {o_clean:,} clean + {sum(o_quarantine.values()):,} quarantine + {o_dup:,} dup")
    print(f"  Net Revenue (completed): ${rev_cents / 100:,.2f} (100% khop ground_truth.json)")
    print(f"  Hot 1% ({n_hot} SP) view share: {actual_hot_views / max(1, total_clean_views) * 100:.2f}%")
    print(f"  Sale spike ratio: {gt['skew_and_sale_verification']['sale_vs_normal_daily_ratio']}x")
    print("============================================================")


def main() -> None:
    parser = argparse.ArgumentParser(description="Kiem chung doc lap du lieu sinh ra")
    parser.add_argument("--input", type=str, default="data_sample", help="Thu muc du lieu can kiem tra")
    args = parser.parse_args()
    target = Path(args.input)
    if not target.is_absolute():
        target = PROJECT_ROOT / target
    verify_dataset(target)


if __name__ == "__main__":
    main()
