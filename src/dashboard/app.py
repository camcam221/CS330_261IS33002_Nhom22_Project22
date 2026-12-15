"""
Streamlit Dashboard - Đề tài 22: Phân tích Hành vi Mua sắm Đa kênh (CS330).

Đọc trực tiếp các bảng tổng hợp Parquet từ tầng Serving (được F01-F05 ghi ra):
- Hiển thị KPI tổng hợp & Đối soát chất lượng dữ liệu (F01)
- Phễu chuyển đổi phiên view -> cart -> purchase (F02)
- Doanh thu thuần hoàn tất theo ngày (Asia/Ho_Chi_Minh), kênh & ngành hàng (F03)
- Top sản phẩm xem nhiều nhưng mua ít kèm phân tích kênh & thiết bị (F04)
- Lưu lượng click cửa sổ 5 phút Near Real-Time theo thời gian Việt Nam (F05)
"""

import json
import sys
from pathlib import Path
from typing import Optional

# Tự động thêm thư mục gốc dự án vào sys.path để chạy được trực tiếp qua `streamlit run src/dashboard/app.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[2]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

from src.common.config_loader import (
    PROJECT_ROOT,
    load_config,
    resolve_execution_mode,
    resolve_storage_paths,
)

st.set_page_config(
    page_title="CS330 - Đề tài 22 | Phân tích hành vi mua sắm đa kênh",
    page_icon="📊",
    layout="wide",
)


def _read_parquet_table(serving_uri: str, table_name: str, mode: str) -> Optional[pd.DataFrame]:
    """Đọc bảng Parquet từ tầng Serving (Local nhanh bằng pyarrow/pandas, Docker dùng Spark/WebHDFS)."""
    if mode == "local":
        table_path = Path(serving_uri) / table_name
        if not table_path.exists():
            return None
        try:
            df = pd.read_parquet(table_path)
            return df
        except Exception:
            return None

    # Docker mode: đọc từ HDFS qua PySpark session được cache
    try:
        spark = _get_cached_spark()
        return spark.read.parquet(f"{serving_uri.rstrip('/')}/{table_name}").toPandas()
    except Exception:
        return None


@st.cache_resource
def _get_cached_spark():
    from src.common.spark_session import create_spark_session

    spark, _ = create_spark_session("CS330_Dashboard_Reader", mode="docker", driver_memory="1g", shuffle_partitions=4)
    return spark


def _read_json_summary(serving_uri: str, filename: str, mode: str) -> Optional[dict]:
    if mode == "local":
        fpath = Path(serving_uri) / filename
        if fpath.exists():
            return json.loads(fpath.read_text(encoding="utf-8"))
    return None


# Nạp cấu hình dự án và tự động nhận diện đường dẫn kho Serving theo chế độ Docker hoặc Local
cfg = load_config()
active_mode = resolve_execution_mode()
default_paths = resolve_storage_paths(cfg, mode=active_mode)

# Thanh bên trái (Sidebar): Bộ lọc chung Thời gian (giờ Việt Nam) & Kênh quảng cáo áp dụng cho mọi Tab
st.sidebar.header("⚙️ Cấu hình & Bộ lọc")
storage_input = st.sidebar.text_input(
    "Thư mục kho Serving",
    value=default_paths["serving"],
    help="Mặc định trỏ tới data_lake/serving (Local) hoặc hdfs://namenode:9000/cs330/project22/serving (Docker)",
)
if st.sidebar.button("🔄 Làm mới dữ liệu (Refresh)"):
    st.cache_data.clear()
    st.rerun()

df_f01 = _read_parquet_table(storage_input, "f01_quality_summary", active_mode)
df_f02_daily = _read_parquet_table(storage_input, "f02_funnel_daily", active_mode)
df_f03_rev = _read_parquet_table(storage_input, "f03_net_revenue_daily", active_mode)
df_f04_top = _read_parquet_table(storage_input, "f04_top_low_conversion", active_mode)
df_f04_cd = _read_parquet_table(storage_input, "f04_by_channel_device", active_mode)
df_f05_stream = _read_parquet_table(storage_input, "f05_stream_clicks_5m", active_mode)
f01_json = _read_json_summary(storage_input, "f01_quality_summary.json", active_mode)

st.title("📊 CS330 – Phân tích Hành vi Mua sắm Đa kênh (Đề tài 22)")
st.caption(
    f"Lớp học phần: **{cfg['project']['class_code']}** | Nhóm: **{cfg['project']['group']}** | "
    f"Lưu trữ: **`{cfg['timezone']['storage_tz']}`** → Hiển thị: **`{cfg['timezone']['display_tz']}`**"
)

if df_f02_daily is None or df_f03_rev is None:
    st.warning(
        "Chưa tìm thấy dữ liệu Serving Parquet. Hãy chạy F01 và F02-F04 trước:\n\n"
        "```powershell\n"
        ".\\.venv\\Scripts\\python.exe -m src.jobs.f01_ingest_clean --input data_sample --mode local\n"
        ".\\.venv\\Scripts\\python.exe -m src.jobs.f02_f04_analytics --mode local --ground-truth data_sample/ground_truth.json\n"
        "```"
    )
    st.stop()

# Chuẩn hóa cột ngày (Asia/Ho_Chi_Minh) và bộ lọc chung (Thời gian + Kênh)
df_f02_daily["session_date_vn"] = pd.to_datetime(df_f02_daily["session_date_vn"]).dt.date
df_f03_rev["order_date_vn"] = pd.to_datetime(df_f03_rev["order_date_vn"]).dt.date
df_f03_rev["net_revenue"] = df_f03_rev["net_revenue"].astype(float)

min_date = min(df_f02_daily["session_date_vn"].min(), df_f03_rev["order_date_vn"].min())
max_date = max(df_f02_daily["session_date_vn"].max(), df_f03_rev["order_date_vn"].max())

selected_dates = st.sidebar.date_input(
    "📅 Khoảng thời gian (Asia/Ho_Chi_Minh)",
    value=(min_date, max_date),
    min_value=min_date,
    max_value=max_date,
)
if isinstance(selected_dates, tuple) and len(selected_dates) == 2:
    d_start, d_end = selected_dates
else:
    d_start, d_end = min_date, max_date

all_channels = sorted(set(df_f02_daily["channel"].unique()).union(set(df_f03_rev["channel"].unique())))
selected_channels = st.sidebar.multiselect("📣 Kênh quảng cáo (Channel)", options=all_channels, default=all_channels)
if not selected_channels:
    selected_channels = all_channels

# Áp dụng bộ lọc Thời gian & Kênh
f02_flt = df_f02_daily[
    (df_f02_daily["session_date_vn"] >= d_start)
    & (df_f02_daily["session_date_vn"] <= d_end)
    & (df_f02_daily["channel"].isin(selected_channels))
]
f03_flt = df_f03_rev[
    (df_f03_rev["order_date_vn"] >= d_start)
    & (df_f03_rev["order_date_vn"] <= d_end)
    & (df_f03_rev["channel"].isin(selected_channels))
]

# Hàng KPI tổng hợp: các tỷ lệ Funnel được tính lại động theo khoảng thời gian & kênh người dùng đang lọc
# Lưu ý mẫu số từng bước theo đúng đặc tả F02: View->Cart chia cho View; Cart->Purchase chia cho Cart
tot_views = int(f02_flt["view_sessions"].sum())
tot_carts = int(f02_flt["cart_sessions"].sum())
tot_buys = int(f02_flt["purchase_sessions"].sum())
tot_rev = float(f03_flt["net_revenue"].sum())
v2c_rate = (tot_carts / tot_views * 100) if tot_views > 0 else 0.0
c2p_rate = (tot_buys / tot_carts * 100) if tot_carts > 0 else 0.0
overall_cr = (tot_buys / tot_views * 100) if tot_views > 0 else 0.0

k1, k2, k3, k4, k5 = st.columns(5)
k1.metric("Phiên Xem (View)", f"{tot_views:,}")
k2.metric("View → Cart", f"{v2c_rate:.2f}%", f"{tot_carts:,} phiên")
k3.metric("Cart → Purchase", f"{c2p_rate:.2f}%", f"{tot_buys:,} đơn")
k4.metric("Chuyển đổi tổng", f"{overall_cr:.2f}%")
k5.metric("Doanh thu thuần (Completed)", f"${tot_rev:,.2f}")

tab1, tab2, tab3, tab4, tab5 = st.tabs(
    [
        "1️⃣ Phễu Funnel (F02)",
        "2️⃣ Doanh thu thuần (F03)",
        "3️⃣ Xem nhiều – Mua ít (F04)",
        "4️⃣ Near Real-Time 5 phút (F05)",
        "5️⃣ Chất lượng dữ liệu (F01)",
    ]
)

with tab1:
    c_left, c_right = st.columns([1, 1.3])
    with c_left:
        st.subheader("Phễu chuyển đổi tổng thể")
        fig_funnel = go.Figure(
            go.Funnel(
                y=["1. View", "2. Add to Cart", "3. Purchase"],
                x=[tot_views, tot_carts, tot_buys],
                textinfo="value+percent previous+percent initial",
            )
        )
        fig_funnel.update_layout(margin=dict(l=20, r=20, t=30, b=20))
        st.plotly_chart(fig_funnel, use_container_width=True)

    with c_right:
        st.subheader("Tỷ lệ chuyển đổi theo Kênh quảng cáo")
        ch_agg = (
            f02_flt.groupby("channel", as_index=False)[["view_sessions", "cart_sessions", "purchase_sessions"]]
            .sum()
            .assign(
                view_to_cart_pct=lambda d: (d["cart_sessions"] / d["view_sessions"].clip(lower=1) * 100).round(2),
                cart_to_buy_pct=lambda d: (d["purchase_sessions"] / d["cart_sessions"].clip(lower=1) * 100).round(2),
                overall_conv_pct=lambda d: (d["purchase_sessions"] / d["view_sessions"].clip(lower=1) * 100).round(2),
            )
            .sort_values("overall_conv_pct", ascending=False)
        )
        fig_ch = px.bar(
            ch_agg,
            x="channel",
            y="overall_conv_pct",
            color="channel",
            text="overall_conv_pct",
            labels={"channel": "Kênh", "overall_conv_pct": "Tỷ lệ chuyển đổi (%)"},
        )
        fig_ch.update_traces(texttemplate="%{text:.2f}%", textposition="outside")
        st.plotly_chart(fig_ch, use_container_width=True)
        st.dataframe(ch_agg, use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Xu hướng Doanh thu thuần theo ngày (Asia/Ho_Chi_Minh)")
    rev_daily = f03_flt.groupby("order_date_vn", as_index=False)["net_revenue"].sum().sort_values("order_date_vn")
    fig_rev_line = px.line(
        rev_daily,
        x="order_date_vn",
        y="net_revenue",
        markers=True,
        labels={"order_date_vn": "Ngày (VN)", "net_revenue": "Doanh thu thuần (USD)"},
    )
    st.plotly_chart(fig_rev_line, use_container_width=True)

    r1, r2 = st.columns(2)
    with r1:
        st.subheader("Doanh thu thuần theo Kênh")
        rev_ch = f03_flt.groupby("channel", as_index=False)["net_revenue"].sum().sort_values("net_revenue", ascending=False)
        fig_rc = px.bar(rev_ch, x="channel", y="net_revenue", color="channel")
        st.plotly_chart(fig_rc, use_container_width=True)
    with r2:
        st.subheader("Doanh thu thuần theo Ngành hàng")
        rev_cat = f03_flt.groupby("category", as_index=False)["net_revenue"].sum().sort_values("net_revenue", ascending=False)
        fig_rcat = px.bar(rev_cat, x="category", y="net_revenue", color="category")
        st.plotly_chart(fig_rcat, use_container_width=True)

    comp_cnt = int(f03_flt["completed_items"].sum())
    canc_cnt = int(f03_flt["cancelled_items"].sum())
    ref_cnt = int(f03_flt["refunded_items"].sum())
    st.info(
        f"Quy tắc F03: Chỉ **{comp_cnt:,}** dòng đơn `completed` được cộng doanh thu thuần; "
        f"**{canc_cnt:,}** dòng `cancelled` và **{ref_cnt:,}** dòng `refunded` được ghi nhận = `0.00`."
    )

with tab3:
    st.subheader("Top Sản phẩm Xem nhiều nhưng Tỷ lệ mua thấp (lọc >= 100 session view)")
    if df_f04_top is None or df_f04_top.empty:
        st.info(
            "Không có sản phẩm nào đạt ngưỡng tối thiểu 100 session view ở tập dữ liệu hiện tại "
            "(bộ `data_sample` chỉ có 5.000 clicks; hãy chạy F01-F04 trên mức S/M/L để xem danh sách đầy đủ)."
        )
    else:
        df_f04_show = df_f04_top.copy()
        df_f04_show["conversion_pct"] = (df_f04_show["conversion_rate"] * 100).round(2)
        st.dataframe(df_f04_show.head(20), use_container_width=True, hide_index=True)

        if df_f04_cd is not None and not df_f04_cd.empty:
            cd_flt = df_f04_cd[df_f04_cd["channel"].isin(selected_channels)].copy()
            cd_agg = (
                cd_flt.groupby(["channel", "device"], as_index=False)[["view_sessions", "purchase_sessions"]]
                .sum()
                .assign(conversion_pct=lambda d: (d["purchase_sessions"] / d["view_sessions"].clip(lower=1) * 100).round(2))
            )
            fig_cd = px.bar(
                cd_agg,
                x="channel",
                y="conversion_pct",
                color="device",
                barmode="group",
                labels={"channel": "Kênh", "conversion_pct": "Tỷ lệ chuyển đổi (%)", "device": "Thiết bị"},
                title="Phân tích tỷ lệ chuyển đổi nhóm sản phẩm xem nhiều theo Kênh & Thiết bị",
            )
            st.plotly_chart(fig_cd, use_container_width=True)

with tab4:
    st.subheader("Số lượng Click theo cửa sổ 5 phút (Near Real-Time - Asia/Ho_Chi_Minh)")
    if df_f05_stream is None or df_f05_stream.empty:
        st.info("Chưa có dữ liệu Streaming trong Serving (`f05_stream_clicks_5m`). Hãy chạy F05 Producer & Consumer.")
    else:
        s_flt = df_f05_stream[df_f05_stream["channel"].isin(selected_channels)].copy()
        s_flt["window_start_vn"] = pd.to_datetime(s_flt["window_start_vn"])
        s_flt = s_flt.sort_values("window_start_vn")
        s_win = s_flt.groupby(["window_start_vn", "channel"], as_index=False)["click_count"].sum()
        fig_st = px.bar(
            s_win,
            x="window_start_vn",
            y="click_count",
            color="channel",
            labels={"window_start_vn": "Cửa sổ 5 phút (Giờ VN)", "click_count": "Số click"},
        )
        st.plotly_chart(fig_st, use_container_width=True)
        st.dataframe(s_flt.tail(30), use_container_width=True, hide_index=True)

with tab5:
    st.subheader("Kiểm toán Chất lượng Dữ liệu & Định luật Bảo toàn F01")
    if df_f01 is not None:
        st.dataframe(df_f01, use_container_width=True, hide_index=True)
    if f01_json:
        c1, c2 = st.columns(2)
        with c1:
            st.write("**Phân loại lỗi Quarantine (Clicks):**")
            st.json(f01_json["clicks"]["quarantine_by_reason"])
        with c2:
            st.write("**Thông số nén lưu trữ Raw → Clean Parquet:**")
            st.json(f01_json["storage_stats"])
