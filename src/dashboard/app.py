"""Streamlit Dashboard - Phiên bản khởi đầu Bước 1 (Kiểm chứng hạ tầng & cấu hình)."""

import streamlit as st

from src.common.config_loader import (
    load_config,
    resolve_execution_mode,
    resolve_storage_paths,
)

st.set_page_config(
    page_title="CS330 - Đề tài 22 | Phân tích hành vi mua sắm đa kênh",
    page_icon="📊",
    layout="wide",
)

cfg = load_config()
mode = resolve_execution_mode()
paths = resolve_storage_paths(cfg, mode=mode)

st.title("📊 CS330 – Phân tích Hành vi Mua sắm Đa kênh (Đề tài 22)")
st.caption(
    f"Lớp học phần: **{cfg['project']['class_code']}** | "
    f"Nhóm: **{cfg['project']['group']}** | "
    f"Chế độ chạy hiện tại: **`{mode.upper()}`**"
)

col1, col2, col3 = st.columns(3)
col1.metric("Storage Timezone", cfg["timezone"]["storage_tz"])
col2.metric("Display Timezone", cfg["timezone"]["display_tz"])
col3.metric("Kafka Topic", cfg["kafka"]["topic_clicks"])

st.subheader("Cấu trúc Phân tầng Lưu trữ (Data Lake Layers)")
layer_rows = [{"Tầng": k.upper(), "Đường dẫn": v} for k, v in paths.items()]
st.table(layer_rows)

st.info(
    "Đây là giao diện kiểm chứng Bước 1. Ở Bước 5, Dashboard sẽ được nâng cấp đầy đủ "
    "với KPI tổng hợp, Biểu đồ Funnel F02, Doanh thu thuần F03, Top sản phẩm F04 và "
    "lưu lượng click 5 phút Near Real-Time F05."
)
