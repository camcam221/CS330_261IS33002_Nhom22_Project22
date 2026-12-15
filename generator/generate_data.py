"""
Data Generator CLI cho Đề tài 22 - Phân tích hành vi mua sắm đa kênh (CS330).

Đặc điểm kỹ thuật:
- Sinh dữ liệu theo lô (batch) + rút mảng ngẫu nhiên vector hóa bằng NumPy để không tràn RAM
  và đạt tốc độ cao (~60.000 - 120.000 events/s) cho cả quy mô M (5M) và L (10M).
- Hỗ trợ tái lập 100% qua --seed (dùng numpy.random.default_rng).
- Tuân thủ chuỗi hành vi hợp lý view -> cart -> purchase trong từng session.
- Tái hiện Data Skew (15% traffic vào 1% sản phẩm hot) và các đợt Sale (x3 traffic).
- Tiêm lỗi có kiểm soát: 1% duplicate, 1% thiếu product_id (view/cart), ~0.2% lỗi miền giá trị/FK,
  và 2% late events (ingest_time > event_time từ 3-20 phút).
- Xuất kèm ground_truth.json (cộng doanh thu bằng đơn vị cents nguyên, tránh sai số float)
  và manifest.json để đối chứng độc lập.
"""

import argparse
import csv
import json
import shutil
import sys
import time
from collections import defaultdict
from datetime import date, datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Tự động thêm thư mục gốc dự án vào sys.path khi chạy trực tiếp `python generator/generate_data.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import numpy as np

from src.common.config_loader import PROJECT_ROOT, load_config

# Bảng tra sẵn 86.400 giây trong ngày thành chuỗi "THH:MM:SSZ" (loại bỏ hoàn toàn format/divmod trong vòng lặp)
SEC_TO_HMS: List[str] = [
    f"T{s // 3600:02d}:{(s % 3600) // 60:02d}:{s % 60:02d}Z" for s in range(86400)
]

# Dải giá tham chiếu (USD) cho từng ngành hàng
CATEGORY_PRICE_RANGES: Dict[str, Tuple[float, float]] = {
    "Electronics": (45.0, 950.0),
    "Fashion": (12.0, 180.0),
    "Home": (18.0, 320.0),
    "Beauty": (8.0, 120.0),
    "Sports": (15.0, 260.0),
    "Books": (6.0, 55.0),
    "Grocery": (3.0, 45.0),
    "Toys": (9.0, 140.0),
}

# Tỷ trọng lưu lượng & tỷ lệ chuyển đổi theo kênh quảng cáo
CHANNEL_SPECS: List[Tuple[str, float, float, float]] = [
    ("organic", 0.28, 0.24, 0.22),
    ("facebook_ads", 0.22, 0.20, 0.17),
    ("google_ads", 0.20, 0.32, 0.28),
    ("tiktok_ads", 0.15, 0.17, 0.14),
    ("direct", 0.10, 0.26, 0.25),
    ("email", 0.05, 0.36, 0.34),
]

CATEGORY_CONV_MULT: Dict[str, float] = {
    "Electronics": 0.72,
    "Fashion": 0.85,
    "Home": 0.90,
    "Beauty": 1.12,
    "Sports": 0.95,
    "Books": 1.18,
    "Grocery": 1.32,
    "Toys": 1.05,
}

DEVICE_SPECS: List[Tuple[str, float]] = [
    ("mobile", 0.64),
    ("desktop", 0.28),
    ("tablet", 0.08),
]


def _build_day_lookup(start_d: date, total_days: int) -> List[str]:
    """Tạo bảng tra nhanh ngày YYYY-MM-DD (dư thêm 3 ngày phòng trường hợp ingest_time qua nửa đêm)."""
    return [(start_d + timedelta(days=i)).isoformat() for i in range(total_days + 3)]


def _compute_sale_days(total_days: int) -> List[int]:
    """Chọn các ngày diễn ra đợt Sale (tăng 3x traffic): 3 đợt x 3 ngày trong chu kỳ 90 ngày."""
    if total_days >= 80:
        candidates = [14, 15, 16, 44, 45, 46, 74, 75, 76]
    elif total_days >= 20:
        candidates = [total_days // 4, total_days // 4 + 1, (3 * total_days) // 4]
    else:
        candidates = [max(0, total_days // 2)]
    return [d for d in candidates if 0 <= d < total_days]


def _generate_products(
    rng: np.random.Generator,
    n_products: int,
    categories: List[str],
    out_dir: Path,
) -> Tuple[List[str], List[str], List[int], int, set]:
    """Sinh bảng danh mục sản phẩm (products.csv)."""
    prod_dir = out_dir / "products"
    prod_dir.mkdir(parents=True, exist_ok=True)
    csv_path = prod_dir / "products.csv"

    n_hot = max(1, int(round(n_products * 0.01)))
    n_bait_total = max(1, int(round(n_products * 0.05)))
    bait_indices = set()
    if n_hot >= 2:
        bait_indices.add(n_hot - 1)
    else:
        bait_indices.add(1 if n_products > 1 else 0)

    extra_idx = n_hot
    while len(bait_indices) < n_bait_total and extra_idx < n_products:
        bait_indices.add(extra_idx)
        extra_idx += 1

    cat_choices = rng.integers(0, len(categories), size=n_products)
    u_prices = rng.random(size=n_products)

    product_ids: List[str] = []
    prod_categories: List[str] = []
    prod_price_cents: List[int] = []

    with csv_path.open("w", encoding="utf-8", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["product_id", "category", "list_price"])
        for i in range(n_products):
            pid = f"P{i + 1:05d}"
            cat = categories[int(cat_choices[i])]
            low, high = CATEGORY_PRICE_RANGES.get(cat, (10.0, 100.0))
            price_val = round(low + float(u_prices[i]) * (high - low), 2)
            cents = int(round(price_val * 100))
            product_ids.append(pid)
            prod_categories.append(cat)
            prod_price_cents.append(cents)
            writer.writerow([pid, cat, f"{cents / 100:.2f}"])

    return product_ids, prod_categories, prod_price_cents, n_hot, bait_indices


class _RandomPool:
    """
    Bộ đệm mảng ngẫu nhiên sinh hàng loạt bằng NumPy (vectorized) rồi chuyển sang list Python.
    Giúp tránh gọi scalar rng.* hàng triệu lần trong vòng lặp Python mà vẫn tái lập 100% theo seed.
    """

    def __init__(
        self,
        rng: np.random.Generator,
        n_users: int,
        n_products: int,
        n_hot: int,
        high_traffic_bait: List[int],
        day_probs: np.ndarray,
        channel_probs: np.ndarray,
        device_probs: np.ndarray,
    ) -> None:
        self.rng = rng
        self.n_users = n_users
        self.n_products = n_products
        self.n_hot = n_hot
        self.high_traffic_bait = high_traffic_bait
        self.n_bait = len(high_traffic_bait)
        self.day_probs = day_probs
        self.channel_probs = channel_probs
        self.device_probs = device_probs

        self.s_len = 0
        self.s_idx = 0
        self.c_len = 0
        self.c_idx = 0

    def refill_sessions(self, size: int) -> None:
        r = self.rng
        self.s_uid = r.integers(1, self.n_users + 1, size=size).tolist()
        self.s_ch = r.choice(len(self.channel_probs), size=size, p=self.channel_probs).tolist()
        self.s_dev = r.choice(len(self.device_probs), size=size, p=self.device_probs).tolist()
        self.s_day = r.choice(len(self.day_probs), size=size, p=self.day_probs).tolist()
        self.s_sec = r.integers(0, 82000, size=size).tolist()
        self.s_nviews = r.choice([1, 2, 3, 4], size=size, p=[0.42, 0.30, 0.18, 0.10]).tolist()
        self.s_ucart = r.random(size=size).tolist()
        self.s_ubuy = r.random(size=size).tolist()
        self.s_cdelta = r.integers(10, 181, size=size).tolist()
        self.s_bdelta = r.integers(10, 301, size=size).tolist()
        # Thuộc tính phục vụ đơn hàng tiềm năng của session
        self.s_ostatus = r.choice(3, size=size, p=[0.82, 0.11, 0.07]).tolist()
        self.s_onlines = r.choice([1, 2, 3], size=size, p=[0.55, 0.30, 0.15]).tolist()
        self.s_len = size
        self.s_idx = 0

    def refill_clicks(self, size: int) -> None:
        r = self.rng
        self.c_vdelta = r.integers(5, 91, size=size).tolist()
        self.c_uhot = r.random(size=size).tolist()
        self.c_hotpick = r.integers(0, self.n_hot, size=size).tolist()
        self.c_ubait = r.random(size=size).tolist()
        if self.n_bait > 0:
            self.c_baitpick = r.integers(0, self.n_bait, size=size).tolist()
        else:
            self.c_baitpick = [0] * size
        if self.n_products > self.n_hot:
            self.c_normpick = r.integers(self.n_hot, self.n_products, size=size).tolist()
        else:
            self.c_normpick = [0] * size
        self.c_ulate = r.random(size=size).tolist()
        self.c_latedelay = r.integers(180, 1201, size=size).tolist()
        self.c_normdelay = r.integers(1, 16, size=size).tolist()
        # Thuộc tính cho từng dòng order_item tiềm năng
        self.c_randprod = r.integers(0, self.n_products, size=size).tolist()
        self.c_disc_sale = r.uniform(0.62, 0.85, size=size).tolist()
        self.c_disc_norm = r.uniform(0.78, 0.98, size=size).tolist()
        self.c_qty = r.choice([1, 2, 3, 4], size=size, p=[0.62, 0.25, 0.09, 0.04]).tolist()
        self.c_len = size
        self.c_idx = 0

    def next_session_idx(self, hint: int) -> int:
        if self.s_idx >= self.s_len:
            self.refill_sessions(max(1024, hint))
        idx = self.s_idx
        self.s_idx += 1
        return idx

    def next_click_idx(self, hint: int) -> int:
        if self.c_idx >= self.c_len:
            self.refill_clicks(max(2048, hint))
        idx = self.c_idx
        self.c_idx += 1
        return idx


def generate_dataset(
    seed: int,
    n_clicks: int,
    start_str: str,
    end_str: str,
    output_dir: Path,
    batch_size: int = 200000,
    rate: float = 0.0,
    n_users: Optional[int] = None,
    n_products: Optional[int] = None,
    scale_name: Optional[str] = None,
) -> Dict[str, Any]:
    """Hàm chính sinh toàn bộ 3 bảng nguồn + ground_truth.json + manifest.json theo lô."""
    t_start_wall = time.perf_counter()
    cfg = load_config()
    categories: List[str] = cfg["domain_rules"]["categories"]

    if n_users is None:
        if scale_name and scale_name in cfg["scales"]:
            n_users = int(cfg["scales"][scale_name]["users"])
        else:
            n_users = max(50, int(round(n_clicks / 100.0)))
    if n_products is None:
        if scale_name and scale_name in cfg["scales"]:
            n_products = int(cfg["scales"][scale_name]["products"])
        else:
            n_products = max(20, min(10000, int(round(n_clicks / 1000.0))))

    start_d = date.fromisoformat(start_str)
    end_d = date.fromisoformat(end_str)
    total_days = (end_d - start_d).days
    if total_days <= 0:
        raise ValueError("--end phai lon hon --start it nhat 1 ngay.")

    start_epoch = int(datetime(start_d.year, start_d.month, start_d.day, tzinfo=timezone.utc).timestamp())
    day_lookup = _build_day_lookup(start_d, total_days)

    # Mô phỏng các đợt Sale lớn: gán trọng số lưu lượng 3.0 cho ngày Sale vs 1.0 cho ngày thường
    # rồi chuẩn hóa thành phân phối xác suất rời rạc day_probs.
    sale_days = _compute_sale_days(total_days)
    sale_day_set = set(sale_days)
    day_weights = np.array([3.0 if d in sale_day_set else 1.0 for d in range(total_days)], dtype=np.float64)
    day_probs = day_weights / day_weights.sum()

    if output_dir.exists():
        shutil.rmtree(output_dir)
    clicks_dir = output_dir / "clicks"
    orders_dir = output_dir / "order_items"
    clicks_dir.mkdir(parents=True, exist_ok=True)
    orders_dir.mkdir(parents=True, exist_ok=True)

    rng = np.random.default_rng(seed)

    # 1. Sinh bảng Product
    product_ids, prod_categories, prod_price_cents, n_hot, bait_indices = _generate_products(
        rng, n_products, categories, output_dir
    )
    high_traffic_bait = sorted([idx for idx in bait_indices if idx >= n_hot])
    is_bait_arr = [i in bait_indices for i in range(n_products)]
    cat_mult_arr = [CATEGORY_CONV_MULT.get(c, 1.0) for c in prod_categories]

    channels = [c[0] for c in CHANNEL_SPECS]
    channel_probs = np.array([c[1] for c in CHANNEL_SPECS], dtype=np.float64)
    channel_cart_p = [c[2] for c in CHANNEL_SPECS]
    channel_buy_p = [c[3] for c in CHANNEL_SPECS]

    devices = [d[0] for d in DEVICE_SPECS]
    device_probs = np.array([d[1] for d in DEVICE_SPECS], dtype=np.float64)
    status_names = ["completed", "cancelled", "refunded"]

    pool = _RandomPool(
        rng=rng,
        n_users=n_users,
        n_products=n_products,
        n_hot=n_hot,
        high_traffic_bait=high_traffic_bait,
        day_probs=day_probs,
        channel_probs=channel_probs,
        device_probs=device_probs,
    )

    clean_event_seq = 0
    quarantine_event_seq = 0
    session_seq = 0
    order_seq = 0
    quarantine_order_seq = 0

    clicks_clean_count = 0
    clicks_dup_count = 0
    clicks_quarantine_counts: Dict[str, int] = defaultdict(int)
    clicks_late_gt_60s = 0
    clicks_late_gt_600s = 0

    orders_clean_count = 0
    orders_dup_count = 0
    orders_quarantine_counts: Dict[str, int] = defaultdict(int)
    orders_status_counts: Dict[str, int] = defaultdict(int)

    # Bộ đếm độc lập cho từng loại bản ghi; cộng doanh thu bằng đơn vị nguyên `cents` (nhân 100)
    # để tránh tuyệt đối sai số làm tròn dấu phẩy động khi đối chứng với F03 DECIMAL(18, 2).
    net_revenue_cents_total = 0
    rev_cents_by_channel: Dict[str, int] = defaultdict(int)
    rev_cents_by_category: Dict[str, int] = defaultdict(int)
    rev_cents_by_date: Dict[str, int] = defaultdict(int)

    hot_view_clicks = 0
    total_clean_views = 0
    sale_day_clean_clicks = 0
    normal_day_clean_clicks = 0

    funnel_sessions_with_view = 0
    funnel_sessions_with_cart = 0
    funnel_sessions_with_purchase = 0

    remaining_clicks = n_clicks
    part_idx = 0
    sec_to_hms = SEC_TO_HMS

    # 2. Vòng lặp sinh theo lô (batch)
    while remaining_clicks > 0:
        batch_target = min(batch_size, remaining_clicks)
        remaining_clicks -= batch_target

        n_dup = int(round(batch_target * 0.01))
        n_missing_pid = int(round(batch_target * 0.01))
        n_bad_type = max(1, int(round(batch_target * 0.001))) if batch_target >= 500 else 0
        n_bad_pid = max(1, int(round(batch_target * 0.001))) if batch_target >= 500 else 0

        if (n_dup + n_missing_pid + n_bad_type + n_bad_pid) >= batch_target:
            n_dup = max(0, batch_target // 10)
            n_missing_pid = max(0, batch_target // 10)
            n_bad_type = 0
            n_bad_pid = 0
        n_clean_target = batch_target - (n_dup + n_missing_pid + n_bad_type + n_bad_pid)

        chunk_hint = min(100000, max(2048, n_clean_target))
        clean_click_lines: List[str] = []
        clean_order_csv_rows: List[List[Any]] = []

        clean_generated = 0
        while clean_generated < n_clean_target:
            need = n_clean_target - clean_generated
            si = pool.next_session_idx(chunk_hint)
            session_seq += 1
            sid = f"S{session_seq:09d}"
            uid = f"U{pool.s_uid[si]:06d}"
            ch_idx = pool.s_ch[si]
            ch = channels[ch_idx]
            dev = devices[pool.s_dev[si]]

            day_idx = pool.s_day[si]
            is_sale_day = day_idx in sale_day_set
            t_cursor = start_epoch + day_idx * 86400 + pool.s_sec[si]

            raw_n_views = pool.s_nviews[si]
            n_views = raw_n_views if raw_n_views <= need else need

            session_viewed_pidxs: List[int] = []
            session_events: List[Tuple[str, int, int]] = []

            for v_i in range(n_views):
                ci = pool.next_click_idx(chunk_hint)
                if v_i > 0:
                    t_cursor += pool.c_vdelta[ci]
                if n_products <= 1:
                    p_idx = 0
                elif pool.c_uhot[ci] < 0.15:
                    p_idx = pool.c_hotpick[ci]
                elif pool.n_bait > 0 and pool.c_ubait[ci] < 0.10:
                    p_idx = high_traffic_bait[pool.c_baitpick[ci]]
                else:
                    p_idx = pool.c_normpick[ci]

                session_viewed_pidxs.append(p_idx)
                session_events.append(("view", t_cursor, p_idx))
                total_clean_views += 1
                if p_idx < n_hot:
                    hot_view_clicks += 1

            anchor_p_idx = session_viewed_pidxs[-1]
            cat_mult = cat_mult_arr[anchor_p_idx]
            bait_mult = 0.12 if is_bait_arr[anchor_p_idx] else 1.0
            sale_conv_mult = 1.25 if is_sale_day else 1.0

            p_cart = channel_cart_p[ch_idx] * cat_mult * bait_mult * sale_conv_mult
            if p_cart > 0.85:
                p_cart = 0.85

            has_cart = (n_views < need) and (pool.s_ucart[si] < p_cart)
            has_purchase = False

            if has_cart:
                t_cursor += pool.s_cdelta[si]
                session_events.append(("cart", t_cursor, anchor_p_idx))
                p_buy = channel_buy_p[ch_idx] * cat_mult * bait_mult * sale_conv_mult
                if p_buy > 0.85:
                    p_buy = 0.85
                if (len(session_events) < need) and (pool.s_ubuy[si] < p_buy):
                    t_cursor += pool.s_bdelta[si]
                    session_events.append(("purchase", t_cursor, anchor_p_idx))
                    has_purchase = True

            funnel_sessions_with_view += 1
            if has_cart:
                funnel_sessions_with_cart += 1
            if has_purchase:
                funnel_sessions_with_purchase += 1

            for ev_type, ev_epoch, p_idx in session_events:
                ci = pool.next_click_idx(chunk_hint)
                clean_event_seq += 1
                eid = f"E{clean_event_seq:010d}"

                if pool.c_ulate[ci] < 0.02:
                    delay_sec = pool.c_latedelay[ci]
                else:
                    delay_sec = pool.c_normdelay[ci]

                if delay_sec > 60:
                    clicks_late_gt_60s += 1
                if delay_sec > 600:
                    clicks_late_gt_600s += 1

                ev_off = ev_epoch - start_epoch
                ev_d, ev_r = divmod(ev_off, 86400)
                ev_iso = day_lookup[ev_d] + sec_to_hms[ev_r]

                ing_off = ev_off + delay_sec
                ing_d, ing_r = divmod(ing_off, 86400)
                ing_iso = day_lookup[ing_d] + sec_to_hms[ing_r]

                pid = product_ids[p_idx]
                clean_click_lines.append(
                    f'{{"event_id":"{eid}","user_id":"{uid}","session_id":"{sid}",'
                    f'"event_time":"{ev_iso}","ingest_time":"{ing_iso}",'
                    f'"event_type":"{ev_type}","product_id":"{pid}",'
                    f'"channel":"{ch}","device":"{dev}"}}'
                )
                clean_generated += 1
                clicks_clean_count += 1
                if is_sale_day:
                    sale_day_clean_clicks += 1
                else:
                    normal_day_clean_clicks += 1

                if ev_type == "purchase":
                    order_seq += 1
                    oid = f"ORD{order_seq:08d}"
                    order_date_utc = ev_iso[:10]
                    status = status_names[pool.s_ostatus[si]]
                    n_lines = pool.s_onlines[si]

                    used_pidxs = [p_idx]
                    for line_id in range(1, n_lines + 1):
                        oci = pool.next_click_idx(chunk_hint)
                        if line_id == 1:
                            item_p_idx = p_idx
                        else:
                            alt_candidates = [x for x in session_viewed_pidxs if x not in used_pidxs]
                            item_p_idx = alt_candidates[0] if alt_candidates else pool.c_randprod[oci]
                            used_pidxs.append(item_p_idx)

                        item_pid = product_ids[item_p_idx]
                        item_cat = prod_categories[item_p_idx]
                        list_cents = prod_price_cents[item_p_idx]

                        discount = pool.c_disc_sale[oci] if is_sale_day else pool.c_disc_norm[oci]
                        unit_cents = int(round(list_cents * discount))
                        if unit_cents < 100:
                            unit_cents = 100
                        if unit_cents == list_cents:
                            unit_cents = max(100, list_cents - 1)

                        qty = pool.c_qty[oci]
                        clean_order_csv_rows.append(
                            [oid, line_id, sid, uid, item_pid, ev_iso, qty, f"{unit_cents / 100:.2f}", status]
                        )
                        orders_clean_count += 1
                        orders_status_counts[status] += 1

                        if status == "completed":
                            line_cents = unit_cents * qty
                            net_revenue_cents_total += line_cents
                            rev_cents_by_channel[ch] += line_cents
                            rev_cents_by_category[item_cat] += line_cents
                            rev_cents_by_date[order_date_utc] += line_cents

        # Sinh hàng loạt các dòng click Lỗi (Quarantine) bằng vector NumPy
        quarantine_click_lines: List[str] = []
        n_q_total = n_missing_pid + n_bad_type + n_bad_pid
        if n_q_total > 0:
            q_uids = rng.integers(1, n_users + 1, size=n_q_total).tolist()
            q_chs = rng.choice(len(channels), size=n_q_total, p=channel_probs).tolist()
            q_devs = rng.choice(len(devices), size=n_q_total, p=device_probs).tolist()
            q_days = rng.choice(total_days, size=n_q_total, p=day_probs).tolist()
            q_secs = rng.integers(0, 82000, size=n_q_total).tolist()
            q_delays = rng.integers(1, 15, size=n_q_total).tolist()
            q_umiss = rng.random(size=n_missing_pid).tolist()
            q_rpids = rng.integers(0, n_products, size=max(1, n_bad_type)).tolist()

            q_idx = 0

            def _emit_q(ev_type: str, pid_json: str, reason: str) -> str:
                nonlocal quarantine_event_seq, q_idx
                quarantine_event_seq += 1
                eid = f"Q{quarantine_event_seq:010d}"
                sid = f"SQ{quarantine_event_seq:09d}"
                uid = f"U{q_uids[q_idx]:06d}"
                ch = channels[q_chs[q_idx]]
                dev = devices[q_devs[q_idx]]
                d_i = q_days[q_idx]
                s_i = q_secs[q_idx]
                ev_iso = day_lookup[d_i] + sec_to_hms[s_i]
                ing_d, ing_r = divmod(d_i * 86400 + s_i + q_delays[q_idx], 86400)
                ing_iso = day_lookup[ing_d] + sec_to_hms[ing_r]
                q_idx += 1
                clicks_quarantine_counts[reason] += 1
                return (
                    f'{{"event_id":"{eid}","user_id":"{uid}","session_id":"{sid}",'
                    f'"event_time":"{ev_iso}","ingest_time":"{ing_iso}",'
                    f'"event_type":"{ev_type}","product_id":{pid_json},'
                    f'"channel":"{ch}","device":"{dev}"}}'
                )

            for m_i in range(n_missing_pid):
                ev_t = "view" if q_umiss[m_i] < 0.85 else "cart"
                quarantine_click_lines.append(_emit_q(ev_t, "null", "missing_product_id"))

            for b_i in range(n_bad_type):
                pid = product_ids[q_rpids[b_i]]
                quarantine_click_lines.append(_emit_q("hover_err", f'"{pid}"', "invalid_event_type"))

            for _ in range(n_bad_pid):
                quarantine_click_lines.append(_emit_q("view", '"P999999"', "unknown_product_id"))

        # Sinh các dòng click Trùng (Duplicate)
        dup_click_lines: List[str] = []
        if n_dup > 0 and clean_click_lines:
            dup_indices = rng.integers(0, len(clean_click_lines), size=n_dup).tolist()
            dup_click_lines = [clean_click_lines[i] for i in dup_indices]
            clicks_dup_count += n_dup

        batch_all_clicks = clean_click_lines + quarantine_click_lines + dup_click_lines
        perm = rng.permutation(len(batch_all_clicks)).tolist()
        click_part_path = clicks_dir / f"part-{part_idx:05d}.jsonl"
        with click_part_path.open("w", encoding="utf-8") as cf:
            cf.write("\n".join(batch_all_clicks[i] for i in perm) + "\n")

        # Xử lý tiêm lỗi & trùng cho bảng order_item
        order_err_rows: List[List[Any]] = []
        n_clean_orders_batch = len(clean_order_csv_rows)
        n_order_dup = int(round(n_clean_orders_batch * 0.01))
        n_order_q = max(1, int(round(n_clean_orders_batch * 0.005))) if n_clean_orders_batch >= 50 else 0

        if n_order_dup > 0 and n_clean_orders_batch > 0:
            dup_o_idxs = rng.integers(0, n_clean_orders_batch, size=n_order_dup).tolist()
            for idx in dup_o_idxs:
                order_err_rows.append(clean_order_csv_rows[idx])
                orders_dup_count += 1

        if n_order_q > 0:
            qo_uids = rng.integers(1, n_users + 1, size=n_order_q).tolist()
            qo_pids = rng.integers(0, n_products, size=n_order_q).tolist()
            qo_days = rng.integers(0, total_days, size=n_order_q).tolist()
            qo_secs = rng.integers(0, 86400, size=n_order_q).tolist()
            for q_i in range(n_order_q):
                quarantine_order_seq += 1
                q_oid = f"ORDQ{quarantine_order_seq:07d}"
                q_sid = f"SQ{quarantine_order_seq:09d}"
                q_uid = f"U{qo_uids[q_i]:06d}"
                q_pid = product_ids[qo_pids[q_i]]
                q_iso = day_lookup[qo_days[q_i]] + sec_to_hms[qo_secs[q_i]]
                err_kind = q_i % 3
                if err_kind == 0:
                    order_err_rows.append([q_oid, 1, q_sid, q_uid, q_pid, q_iso, 0, "15.00", "completed"])
                    orders_quarantine_counts["invalid_qty_or_price"] += 1
                elif err_kind == 1:
                    order_err_rows.append([q_oid, 1, q_sid, q_uid, q_pid, q_iso, 1, "15.00", "pending_err"])
                    orders_quarantine_counts["invalid_status"] += 1
                else:
                    order_err_rows.append([q_oid, 1, q_sid, q_uid, "P999999", q_iso, 1, "15.00", "completed"])
                    orders_quarantine_counts["unknown_product_id"] += 1

        order_part_path = orders_dir / f"part-{part_idx:05d}.csv"
        with order_part_path.open("w", encoding="utf-8", newline="") as of:
            writer = csv.writer(of)
            writer.writerow(
                ["order_id", "line_id", "session_id", "user_id", "product_id", "order_time", "qty", "unit_price", "status"]
            )
            writer.writerows(clean_order_csv_rows)
            if order_err_rows:
                writer.writerows(order_err_rows)

        part_idx += 1

    clicks_q_total = sum(clicks_quarantine_counts.values())
    clicks_total_raw = clicks_clean_count + clicks_q_total + clicks_dup_count
    assert clicks_total_raw == n_clicks, f"Lệch tổng clicks: {clicks_total_raw} != {n_clicks}"

    orders_q_total = sum(orders_quarantine_counts.values())
    orders_total_raw = orders_clean_count + orders_q_total + orders_dup_count

    def _dir_stats(path: Path) -> Tuple[int, int]:
        files = [p for p in path.rglob("*") if p.is_file()]
        return len(files), sum(p.stat().st_size for p in files)

    p_files, p_bytes = _dir_stats(output_dir / "products")
    c_files, c_bytes = _dir_stats(clicks_dir)
    o_files, o_bytes = _dir_stats(orders_dir)
    total_bytes = p_bytes + c_bytes + o_bytes

    avg_sale_clicks = sale_day_clean_clicks / max(1, len(sale_days))
    avg_normal_clicks = normal_day_clean_clicks / max(1, total_days - len(sale_days))
    sale_spike_ratio = round(avg_sale_clicks / max(1e-9, avg_normal_clicks), 3)
    hot_share = round(hot_view_clicks / max(1, total_clean_views), 4)

    ground_truth = {
        "seed": seed,
        "scale": scale_name or "custom",
        "date_range_utc": {"start": start_str, "end": end_str, "days": total_days, "sale_day_offsets": sale_days},
        "clicks": {
            "total_raw": clicks_total_raw,
            "clean": clicks_clean_count,
            "quarantine_total": clicks_q_total,
            "quarantine_by_reason": dict(clicks_quarantine_counts),
            "duplicate": clicks_dup_count,
            "late_events_gt_60s": clicks_late_gt_60s,
            "late_events_gt_600s": clicks_late_gt_600s,
        },
        "order_items": {
            "total_raw": orders_total_raw,
            "clean": orders_clean_count,
            "quarantine_total": orders_q_total,
            "quarantine_by_reason": dict(orders_quarantine_counts),
            "duplicate": orders_dup_count,
            "clean_status_counts": dict(orders_status_counts),
        },
        "net_revenue": {
            "completed_total": round(net_revenue_cents_total / 100.0, 2),
            "completed_total_cents": net_revenue_cents_total,
            "by_channel": {k: round(v / 100.0, 2) for k, v in sorted(rev_cents_by_channel.items())},
            "by_channel_cents": dict(sorted(rev_cents_by_channel.items())),
            "by_category": {k: round(v / 100.0, 2) for k, v in sorted(rev_cents_by_category.items())},
            "by_category_cents": dict(sorted(rev_cents_by_category.items())),
            "by_date_utc": {k: round(v / 100.0, 2) for k, v in sorted(rev_cents_by_date.items())},
        },
        "funnel_reference": {
            "sessions_with_view": funnel_sessions_with_view,
            "sessions_with_cart": funnel_sessions_with_cart,
            "sessions_with_purchase": funnel_sessions_with_purchase,
        },
        "skew_and_sale_verification": {
            "hot_products_count": n_hot,
            "total_products": n_products,
            "hot_1pct_view_share": hot_share,
            "sale_vs_normal_daily_ratio": sale_spike_ratio,
        },
    }

    duration_sec = round(time.perf_counter() - t_start_wall, 3)
    manifest = {
        "generated_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "seed": seed,
        "scale": scale_name or "custom",
        "n_clicks_requested": n_clicks,
        "n_users": n_users,
        "n_products": n_products,
        "start_utc": start_str,
        "end_utc": end_str,
        "batch_size": batch_size,
        "target_stream_rate_eps": rate,
        "generation_duration_sec": duration_sec,
        "generation_throughput_eps": round(n_clicks / max(0.001, duration_sec), 1),
        "storage": {
            "total_bytes": total_bytes,
            "total_mb": round(total_bytes / (1024 * 1024), 3),
            "products": {"files": p_files, "bytes": p_bytes},
            "clicks": {"files": c_files, "bytes": c_bytes, "rows": clicks_total_raw},
            "order_items": {"files": o_files, "bytes": o_bytes, "rows": orders_total_raw},
        },
    }

    with (output_dir / "ground_truth.json").open("w", encoding="utf-8") as gf:
        json.dump(ground_truth, gf, indent=2, ensure_ascii=False)
    with (output_dir / "manifest.json").open("w", encoding="utf-8") as mf:
        json.dump(manifest, mf, indent=2, ensure_ascii=False)

    return {"ground_truth": ground_truth, "manifest": manifest}


def parse_args() -> argparse.Namespace:
    cfg = load_config()
    parser = argparse.ArgumentParser(description="Generator CLI - CS330 De tai 22")
    parser.add_argument("--seed", type=int, default=42, help="Seed ngau nhien de tai lap 100%%")
    parser.add_argument(
        "--scale",
        choices=["sample", "S", "M", "L"],
        default=None,
        help="Chon nhanh quy mo mau (sample=5k, S=1M, M=5M, L=10M)",
    )
    parser.add_argument("--n", type=int, default=None, help="So luong su kien click can sinh (ghi de --scale)")
    parser.add_argument("--n-users", type=int, default=None, help="So luong user_id")
    parser.add_argument("--n-products", type=int, default=None, help="So luong product_id")
    parser.add_argument("--start", type=str, default="2026-01-01", help="Ngay bat dau UTC (YYYY-MM-DD)")
    parser.add_argument("--end", type=str, default="2026-04-01", help="Ngay ket thuc UTC exclusive (YYYY-MM-DD)")
    parser.add_argument("--output", type=str, default="data_sample", help="Thu muc dau ra")
    parser.add_argument("--batch-size", type=int, default=200000, help="Kich thuoc moi lo ghi ra dia")
    parser.add_argument("--rate", type=float, default=100.0, help="Toc do phat stream tham chieu (events/sec)")

    args = parser.parse_args()
    if args.n is None:
        if args.scale:
            args.n = int(cfg["scales"][args.scale]["clicks"])
        else:
            args.n = int(cfg["scales"]["sample"]["clicks"])
    return args


def main() -> None:
    args = parse_args()
    out_path = Path(args.output)
    if not out_path.is_absolute():
        out_path = PROJECT_ROOT / out_path

    res = generate_dataset(
        seed=args.seed,
        n_clicks=args.n,
        start_str=args.start,
        end_str=args.end,
        output_dir=out_path,
        batch_size=args.batch_size,
        rate=args.rate,
        n_users=args.n_users,
        n_products=args.n_products,
        scale_name=args.scale,
    )
    gt = res["ground_truth"]
    mf = res["manifest"]
    print("============================================================")
    print(f"Generator CS330 De tai 22 | Scale: {mf['scale']} | Seed: {mf['seed']}")
    print(f"Output: {out_path}")
    print(f"Clicks: {gt['clicks']['total_raw']:,} (Clean={gt['clicks']['clean']:,}, Quarantine={gt['clicks']['quarantine_total']:,}, Dup={gt['clicks']['duplicate']:,})")
    print(f"Order Items: {gt['order_items']['total_raw']:,} (Clean={gt['order_items']['clean']:,}, Quarantine={gt['order_items']['quarantine_total']:,}, Dup={gt['order_items']['duplicate']:,})")
    print(f"Completed Net Revenue: ${gt['net_revenue']['completed_total']:,.2f}")
    print(f"Hot 1% View Share: {gt['skew_and_sale_verification']['hot_1pct_view_share']*100:.2f}% | Sale Spike: {gt['skew_and_sale_verification']['sale_vs_normal_daily_ratio']}x")
    print(f"Size: {mf['storage']['total_mb']} MB | Time: {mf['generation_duration_sec']}s ({mf['generation_throughput_eps']:,.0f} ev/s)")
    print("============================================================")


if __name__ == "__main__":
    main()
