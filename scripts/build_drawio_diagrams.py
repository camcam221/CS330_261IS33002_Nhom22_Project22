"""
Tạo bộ 5 sơ đồ chuẩn Draw.io (.drawio XML) cho Báo cáo CS330 Đề tài 22
và tự động kết xuất SVG trực tiếp từ cây mxGraphModel sang PNG độ phân giải cao (2x)
thông qua Microsoft Edge Headless (CDP) — hoạt động ổn định 100% cả khi ngoại tuyến.

Các file .drawio sinh ra trong docs/diagrams/ đều tuân thủ chuẩn <mxfile> của Draw.io,
mở và chỉnh sửa trực tiếp được trên https://app.diagrams.net hoặc Draw.io Desktop.
"""

import base64
import html as html_lib
import json
import re
import shutil
import subprocess
import sys
import tempfile
import time
import urllib.request
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Dict, List, Optional, Tuple

# Tự động thêm thư mục gốc dự án vào sys.path
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import websocket

from src.common.config_loader import PROJECT_ROOT


# ==============================================================================
# Lớp hỗ trợ dựng XML chuẩn Draw.io (<mxfile><diagram><mxGraphModel>...)
# ==============================================================================
class DrawioBuilder:
    """Bộ dựng cây phần tử mxCell chuẩn Draw.io để đảm bảo mở mượt trên app.diagrams.net."""

    def __init__(self, diagram_name: str, width: int = 1200, height: int = 700) -> None:
        self.diagram_name = diagram_name
        self.width = width
        self.height = height
        self._next_id = 2
        self._cells: List[ET.Element] = []

    def _alloc_id(self, custom_id: Optional[str] = None) -> str:
        if custom_id:
            return custom_id
        cid = f"c_{self._next_id}"
        self._next_id += 1
        return cid

    def add_vertex(
        self,
        value: str,
        x: int,
        y: int,
        w: int,
        h: int,
        style: str,
        parent: str = "1",
        cell_id: Optional[str] = None,
    ) -> str:
        cid = self._alloc_id(cell_id)
        cell = ET.Element(
            "mxCell",
            {
                "id": cid,
                "value": value,
                "style": style,
                "vertex": "1",
                "parent": parent,
            },
        )
        ET.SubElement(
            cell,
            "mxGeometry",
            {"x": str(x), "y": str(y), "width": str(w), "height": str(h), "as": "geometry"},
        )
        self._cells.append(cell)
        return cid

    def add_edge(
        self,
        source: str,
        target: str,
        value: str = "",
        style: str = "edgeStyle=orthogonalEdgeStyle;rounded=1;orthogonalLoop=1;jettySize=auto;html=1;strokeColor=#334155;strokeWidth=1.6;endArrow=classic;",
        parent: str = "1",
        waypoints: Optional[List[Tuple[int, int]]] = None,
    ) -> str:
        cid = self._alloc_id()
        cell = ET.Element(
            "mxCell",
            {
                "id": cid,
                "value": value,
                "style": style,
                "edge": "1",
                "parent": parent,
                "source": source,
                "target": target,
            },
        )
        geom = ET.SubElement(cell, "mxGeometry", {"relative": "1", "as": "geometry"})
        if waypoints:
            arr = ET.SubElement(geom, "Array", {"as": "points"})
            for wx, wy in waypoints:
                ET.SubElement(arr, "mxPoint", {"x": str(wx), "y": str(wy)})
        self._cells.append(cell)
        return cid

    def to_xml_string(self) -> str:
        mxfile = ET.Element("mxfile", {"host": "app.diagrams.net", "type": "device"})
        diagram = ET.SubElement(mxfile, "diagram", {"id": "diag_1", "name": self.diagram_name})
        model = ET.SubElement(
            diagram,
            "mxGraphModel",
            {
                "dx": "1200",
                "dy": "800",
                "grid": "1",
                "gridSize": "10",
                "guides": "1",
                "tooltips": "1",
                "connect": "1",
                "arrows": "1",
                "fold": "1",
                "page": "1",
                "pageScale": "1",
                "pageWidth": str(self.width),
                "pageHeight": str(self.height),
                "background": "#FFFFFF",
            },
        )
        root = ET.SubElement(model, "root")
        ET.SubElement(root, "mxCell", {"id": "0"})
        ET.SubElement(root, "mxCell", {"id": "1", "parent": "0"})
        for c in self._cells:
            root.append(c)
        return ET.tostring(mxfile, encoding="unicode")


# ==============================================================================
# 1. Biểu đồ UML Use Case Tổng quát (Hình 1.1)
# ==============================================================================
def build_usecase_diagram() -> DrawioBuilder:
    b = DrawioBuilder("UseCase_CS330_Project22", width=1180, height=690)

    # Khung ranh giới hệ thống (System Boundary)
    b.add_vertex(
        "<b>Hệ thống Phân tích Hành vi Mua sắm Đa kênh (CS330 - Đề tài 22)</b>",
        x=235,
        y=25,
        w=710,
        h=640,
        style="rounded=0;whiteSpace=wrap;html=1;verticalAlign=top;fillColor=#F8FAFC;strokeColor=#0B1F5C;strokeWidth=2;fontSize=14;fontColor=#0B1F5C;spacingTop=8;",
    )

    actor_style = "shape=umlActor;verticalLabelPosition=bottom;verticalAlign=top;html=1;outlineConnect=0;fillColor=#E0F2FE;strokeColor=#0B1F5C;strokeWidth=2;fontSize=12;fontStyle=1;"
    a_de = b.add_vertex("Kỹ sư Dữ liệu\n(Data Engineer)", x=80, y=145, w=50, h=92, style=actor_style)
    a_bm = b.add_vertex("Quản lý Kinh doanh\n(Business Manager)", x=1045, y=220, w=50, h=92, style=actor_style)
    a_mk = b.add_vertex("Chuyên viên Marketing\n(Marketing Analyst)", x=1045, y=455, w=50, h=92, style=actor_style)

    uc_main = "ellipse;whiteSpace=wrap;html=1;fillColor=#DBEAFE;strokeColor=#1D4ED8;strokeWidth=1.8;fontSize=12;fontStyle=1;fontColor=#0F172A;"
    uc_inc = "ellipse;whiteSpace=wrap;html=1;fillColor=#FEF3C7;strokeColor=#B45309;strokeWidth=1.5;fontSize=11;fontColor=#0F172A;"

    # Các Use Case chính (Cột trái trong khung)
    uc1 = b.add_vertex("UC01: Sinh dữ liệu S/M/L\nvà tệp Ground Truth", x=270, y=68, w=235, h=62, style=uc_main)
    uc2 = b.add_vertex("UC02: Thu nhận & Làm sạch\nTầng Raw → Clean (F01)", x=270, y=156, w=235, h=62, style=uc_main)
    uc3 = b.add_vertex("UC06: Xử lý Luồng Click 5p\nNear Real-Time (F05)", x=270, y=268, w=235, h=62, style=uc_main)
    uc4 = b.add_vertex("UC04: Tính Doanh thu thuần\nCompleted theo ngày/kênh (F03)", x=270, y=365, w=245, h=62, style=uc_main)
    uc5 = b.add_vertex("UC03: Phân tích Phễu mua sắm\nSession Funnel (F02)", x=270, y=462, w=235, h=62, style=uc_main)
    uc6 = b.add_vertex("UC05: Tìm SP xem nhiều\nnhưng tỷ lệ mua thấp (F04)", x=270, y=558, w=235, h=62, style=uc_main)
    uc7 = b.add_vertex("UC07: Khai thác Dashboard\n(Lọc Ngày VN & Kênh)", x=675, y=452, w=235, h=68, style=uc_main)

    inc1 = b.add_vertex("Cách ly bản ghi lỗi\n(Quarantine + error_reason)", x=675, y=64, w=235, h=56, style=uc_inc)
    inc2 = b.add_vertex("Khử trùng khóa chính\n(Window Partition Dedup)", x=675, y=144, w=235, h=56, style=uc_inc)
    inc3 = b.add_vertex("Xử lý Late Events 2%\n(Watermark 10p & Checkpoint)", x=675, y=224, w=235, h=56, style=uc_inc)
    inc4 = b.add_vertex("Đối chứng Ground Truth\n(Chính xác 100% cents)", x=675, y=342, w=235, h=56, style=uc_inc)

    assoc = "edgeStyle=straight;endArrow=none;html=1;strokeColor=#1E293B;strokeWidth=1.6;"
    inc_edge = "edgeStyle=straight;endArrow=open;dashed=1;dashPattern=6 4;html=1;strokeColor=#B45309;strokeWidth=1.5;fontSize=10;fontStyle=2;labelBackgroundColor=#F8FAFC;"

    for u in (uc1, uc2, uc3):
        b.add_edge(a_de, u, style=assoc)
    # Định tuyến Quản lý Kinh doanh -> UC06 đi qua khe trống y=308 giữa inc3 và inc4 để không cắt qua oval
    b.add_edge(a_bm, uc3, style=assoc, waypoints=[(958, 275), (958, 308), (560, 308)])
    b.add_edge(a_bm, uc4, style=assoc)
    b.add_edge(a_bm, uc7, style=assoc)
    for u in (uc6, uc7):
        b.add_edge(a_mk, u, style=assoc)
    # Định tuyến Marketing -> UC03 đi ngay dưới UC07 để không cắt ngang oval UC07
    b.add_edge(a_mk, uc5, style=assoc, waypoints=[(958, 528), (545, 528)])

    b.add_edge(uc2, inc1, value="<<include>>", style=inc_edge)
    b.add_edge(uc2, inc2, value="<<include>>", style=inc_edge)
    b.add_edge(uc3, inc3, value="<<include>>", style=inc_edge)
    b.add_edge(uc4, inc4, value="<<include>>", style=inc_edge)
    b.add_edge(uc7, uc4, value="<<include>>", style=inc_edge)
    b.add_edge(uc7, uc5, value="<<include>>", style=inc_edge)
    b.add_edge(uc7, uc6, value="<<include>>", style=inc_edge)
    return b


# ==============================================================================
# 2. Biểu đồ Phân rã Chức năng Hệ thống (Hình 1.2)
# ==============================================================================
def build_functional_tree() -> DrawioBuilder:
    b = DrawioBuilder("Functional_Tree_Project22", width=1280, height=580)

    root_s = "rounded=1;whiteSpace=wrap;html=1;fillColor=#0B1F5C;strokeColor=#0B1F5C;fontColor=#FFFFFF;fontSize=14;fontStyle=1;"
    l1_s = "rounded=1;whiteSpace=wrap;html=1;fillColor=#DBEAFE;strokeColor=#1D4ED8;strokeWidth=1.8;fontColor=#0F172A;fontSize=12;fontStyle=1;"
    l2_s = "rounded=1;whiteSpace=wrap;html=1;fillColor=#F8FAFC;strokeColor=#475569;strokeWidth=1.4;fontColor=#0F172A;fontSize=11;align=left;spacingLeft=10;"

    root = b.add_vertex(
        "<b>HỆ THỐNG PHÂN TÍCH HÀNH VI MUA SẮM ĐA KÊNH</b><br/>(CS330 - Nhóm 22 - Đề tài 22)",
        x=390,
        y=30,
        w=500,
        h=64,
        style=root_s,
    )

    branches = [
        (
            "1. Sinh dữ liệu & Đối chứng",
            [
                "1.1. Sinh 3 bảng nguồn S/M/L\n(1M - 10M clicks, 90 ngày)",
                "1.2. Tái hiện Skew 15%-1%\nvà Đợt Sale tăng 3x traffic",
                "1.3. Tiêm lỗi có kiểm soát\n(1% Dup, 1% Null, 2% Late)",
                "1.4. Xuất Ground Truth (cents)\nvà tệp Manifest JSON",
            ],
        ),
        (
            "2. Thu nhận & Làm sạch (F01)",
            [
                "2.1. Đọc Schema tường minh\nở chế độ PERMISSIVE",
                "2.2. Cách ly lỗi Quarantine\nkèm cột error_reason",
                "2.3. Khử trùng bằng Window\n& Bảo toàn 100% tổng",
                "2.4. Ghi Clean Parquet Snappy\nphân vùng theo ngày",
            ],
        ),
        (
            "3. Phân tích Batch (F02 - F04)",
            [
                "3.1. F02: Phễu Session Funnel\n(t_view <= t_cart <= t_buy)",
                "3.2. F03: Doanh thu thuần\ncompleted DECIMAL(18,2)",
                "3.3. F04: Top SP xem nhiều -\nmua ít (lọc >= 100 views)",
                "3.4. Đọc ngược từ kho Clean\nvà đối chứng 100% GT",
            ],
        ),
        (
            "4. Xử lý Luồng NRT (F05)",
            [
                "4.1. Replay Stream >=100 ev/s\nqua Kafka hoặc File Stream",
                "4.2. Cửa sổ 5 phút cố định\ntheo dấu thời gian event_time",
                "4.3. Watermark 10 phút xử lý\n2% sự kiện đến muộn",
                "4.4. Checkpoint & foreachBatch\nchống nhân đôi khi restart",
            ],
        ),
        (
            "5. Dashboard & Kiểm chứng",
            [
                "5.1. Streamlit Dashboard 5 Tab\nhiển thị múi giờ VN (UTC+7)",
                "5.2. Bộ lọc động Thời gian\nvà Kênh quảng cáo",
                "5.3. Bộ Unit Test tự động\nPytest (6/6 PASSED)",
                "5.4. Benchmark S/M/L, Tuning\n& Explain Plan chi tiết",
            ],
        ),
    ]

    edge_tree = "edgeStyle=orthogonalEdgeStyle;rounded=0;html=1;strokeColor=#334155;strokeWidth=1.6;endArrow=classic;exitX=0.5;exitY=1;entryX=0.5;entryY=0;"
    edge_left = "edgeStyle=orthogonalEdgeStyle;rounded=0;html=1;strokeColor=#64748B;strokeWidth=1.4;endArrow=classic;exitX=0.06;exitY=1;entryX=0;entryY=0.5;"

    col_w = 232
    gap = 18
    start_x = 24
    for i, (title, items) in enumerate(branches):
        cx = start_x + i * (col_w + gap)
        l1_id = b.add_vertex(title, x=cx, y=145, w=col_w, h=52, style=l1_s)
        b.add_edge(root, l1_id, style=edge_tree, waypoints=[(640, 120), (cx + col_w // 2, 120)])
        for j, item in enumerate(items):
            cy = 238 + j * 78
            l2_id = b.add_vertex(item, x=cx + 22, y=cy, w=col_w - 22, h=58, style=l2_s)
            # Tạo đường trục dọc bên trái (cx + 10) rồi rẽ ngang 90 độ vào từng hộp con để không cắt qua chữ
            b.add_edge(l1_id, l2_id, style=edge_left, waypoints=[(cx + 10, 197), (cx + 10, cy + 29)])

    return b


# ==============================================================================
# 3. Kiến trúc Tổng thể Pipeline Nguồn -> Đích (Hình 2.1)
# ==============================================================================
def build_architecture_diagram() -> DrawioBuilder:
    b = DrawioBuilder("Pipeline_Architecture_Project22", width=1280, height=600)

    zone_s = "rounded=1;whiteSpace=wrap;html=1;verticalAlign=top;fillColor=#F8FAFC;strokeColor=#94A3B8;dashed=1;dashPattern=6 4;fontSize=12;fontStyle=1;fontColor=#0B1F5C;spacingTop=6;"
    b.add_vertex("1. NGUỒN SINH DỮ LIỆU", x=20, y=25, w=210, h=555, style=zone_s)
    b.add_vertex("2. TẦNG RAW & BỘ ĐỆM", x=255, y=25, w=220, h=555, style=zone_s)
    b.add_vertex("3. XỬ LÝ PYSPARK 3.5.3", x=500, y=25, w=300, h=555, style=zone_s)
    b.add_vertex("4. TẦNG SERVING PARQUET", x=825, y=25, w=220, h=555, style=zone_s)
    b.add_vertex("5. KHAI THÁC & KIỂM CHỨNG", x=1070, y=25, w=190, h=555, style=zone_s)

    n_src = b.add_vertex(
        "<b>Generator CLI (NumPy)</b><br/>--seed 42 | S/M/L (1M-10M)<br/>• clicks/*.jsonl (JSONL)<br/>• order_items/*.csv (CSV)<br/>• products.csv (CSV)",
        x=35,
        y=105,
        w=180,
        h=150,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#E0F2FE;strokeColor=#0369A1;strokeWidth=1.8;fontSize=11;",
    )
    n_gt = b.add_vertex(
        "<b>Ground Truth Độc lập</b><br/>• ground_truth.json<br/>• manifest.json<br/>(Doanh thu bằng cents)",
        x=35,
        y=345,
        w=180,
        h=110,
        style="shape=note;whiteSpace=wrap;html=1;backgroundOutline=1;fillColor=#FEF9C3;strokeColor=#A16207;strokeWidth=1.6;fontSize=11;",
    )

    n_raw = b.add_vertex(
        "<b>Tầng RAW (HDFS / Local)</b><br/>/cs330/project22/raw<br/>Lưu dữ liệu thô nguyên bản<br/>(Schema tường minh)",
        x=270,
        y=105,
        w=190,
        h=120,
        style="shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=12;fillColor=#FEF3C7;strokeColor=#B45309;strokeWidth=1.8;fontSize=11;",
    )
    n_stream_buf = b.add_vertex(
        "<b>Stream Source (Replay)</b><br/>Kafka KRaft (click_events)<br/>hoặc File Stream Staging<br/>(>= 100 ev/s, 2% late)",
        x=270,
        y=340,
        w=190,
        h=120,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FCE7F3;strokeColor=#BE185D;strokeWidth=1.8;fontSize=11;",
    )

    n_f01 = b.add_vertex(
        "<b>Job F01: Ingest & Clean</b><br/>• Broadcast Check FK product<br/>• Cách ly Quarantine + lý do<br/>• Khử trùng Window(ingest_ts)",
        x=520,
        y=75,
        w=260,
        h=100,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#DCFCE7;strokeColor=#15803D;strokeWidth=1.8;fontSize=11;",
    )
    n_clean_q = b.add_vertex(
        "<b>Clean & Quarantine Parquet</b><br/>• clean/* (Snappy, partitionBy date)<br/>• quarantine/* (cột error_reason)<br/><i>(Bắt buộc đọc lại cho F02-F04)</i>",
        x=520,
        y=200,
        w=260,
        h=92,
        style="shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=10;fillColor=#BBF7D0;strokeColor=#166534;strokeWidth=1.6;fontSize=11;",
    )
    n_f02 = b.add_vertex(
        "<b>Job F02 - F04: Batch Analytics</b><br/>• F02: Session Funnel (t1<=t2<=t3)<br/>• F03: Net Revenue DECIMAL(18,2)<br/>• F04: Top SP Xem nhiều Mua ít",
        x=520,
        y=314,
        w=260,
        h=90,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#DBEAFE;strokeColor=#1D4ED8;strokeWidth=1.8;fontSize=11;",
    )
    n_f05 = b.add_vertex(
        "<b>Job F05: Structured Streaming</b><br/>• Window 5 phút (event_time)<br/>• Watermark 10p + Checkpoint<br/>• foreachBatch Idempotent",
        x=520,
        y=428,
        w=260,
        h=95,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#EDE9FE;strokeColor=#6D28D9;strokeWidth=1.8;fontSize=11;",
    )

    n_srv = b.add_vertex(
        "<b>Kho Tầng SERVING</b><br/>(Parquet tổng hợp)<br/>• f01_quality_summary<br/>• f02_funnel_daily / channel<br/>• f03_net_revenue_daily<br/>• f04_top_low_conversion<br/>• f05_stream_clicks_5m",
        x=840,
        y=165,
        w=190,
        h=240,
        style="shape=cylinder3;whiteSpace=wrap;html=1;boundedLbl=1;backgroundOutline=1;size=14;fillColor=#DBEAFE;strokeColor=#1E40AF;strokeWidth=1.8;fontSize=11;",
    )

    n_ui = b.add_vertex(
        "<b>Streamlit Dashboard</b><br/>5 Tab trực quan (Plotly)<br/>Múi giờ Asia/Ho_Chi_Minh<br/>Lọc Ngày & Kênh",
        x=1085,
        y=145,
        w=160,
        h=125,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#FFEDD5;strokeColor=#C2410C;strokeWidth=1.8;fontSize=11;",
    )
    n_ver = b.add_vertex(
        "<b>Đối chứng & Benchmark</b><br/>• Pytest 6/6 PASSED<br/>• Khớp 100% Ground Truth<br/>• Báo cáo Word & Slide",
        x=1085,
        y=330,
        w=160,
        h=125,
        style="rounded=1;whiteSpace=wrap;html=1;fillColor=#F1F5F9;strokeColor=#334155;strokeWidth=1.6;fontSize=11;",
    )

    e_std = "edgeStyle=orthogonalEdgeStyle;rounded=1;html=1;strokeColor=#334155;strokeWidth=1.8;endArrow=classic;"
    e_dash = "edgeStyle=orthogonalEdgeStyle;rounded=1;html=1;dashed=1;strokeColor=#A16207;strokeWidth=1.6;endArrow=classic;labelBackgroundColor=#FFFFFF;fontSize=11;fontStyle=1;"
    b.add_edge(n_src, n_raw, style=e_std)
    b.add_edge(n_src, n_stream_buf, style=e_std, waypoints=[(238, 220), (238, 400)])
    b.add_edge(n_raw, n_f01, style=e_std)
    b.add_edge(n_f01, n_clean_q, style=e_std)
    b.add_edge(n_clean_q, n_f02, style=e_std)
    b.add_edge(n_stream_buf, n_f05, style=e_std, waypoints=[(490, 400), (490, 475)])
    b.add_edge(n_f01, n_srv, style=e_std, waypoints=[(808, 125), (808, 215)])
    b.add_edge(n_f02, n_srv, style=e_std, waypoints=[(808, 359), (808, 295)])
    b.add_edge(n_f05, n_srv, style=e_std, waypoints=[(808, 475), (808, 350)])
    b.add_edge(n_srv, n_ui, style=e_std)
    b.add_edge(n_srv, n_ver, style=e_std)
    b.add_edge(n_gt, n_ver, value="Đối soát 100%", style=e_dash, waypoints=[(125, 550), (1165, 550)])
    return b


# ==============================================================================
# 4. Lược đồ Quan hệ Dữ liệu ERD (Hình 2.2)
# ==============================================================================
def build_erd_schema() -> DrawioBuilder:
    b = DrawioBuilder("Data_Schema_ERD_Project22", width=1260, height=620)

    def make_table(title: str, x: int, y: int, w: int, rows: List[Tuple[str, str, str]], hdr_color: str = "#0B1F5C") -> str:
        row_h = 28
        total_h = 34 + len(rows) * row_h
        tbl_id = b.add_vertex(
            title,
            x=x,
            y=y,
            w=w,
            h=total_h,
            style=f"swimlane;fontStyle=1;childLayout=stackLayout;horizontal=1;startSize=34;horizontalStack=0;resizeParent=1;resizeParentMax=0;resizeLast=0;collapsible=0;marginBottom=0;whiteSpace=wrap;html=1;fillColor={hdr_color};fontColor=#FFFFFF;strokeColor={hdr_color};strokeWidth=1.8;fontSize=12;",
        )
        for idx_r, (key_tag, col_name, col_type) in enumerate(rows):
            bg = "#FEF9C3" if "PK" in key_tag else ("#E0F2FE" if "FK" in key_tag else "#FFFFFF")
            label = f"<b>[{key_tag}]</b> {col_name} : <i>{col_type}</i>" if key_tag else f"     {col_name} : <i>{col_type}</i>"
            b.add_vertex(
                label,
                x=0,
                y=34 + idx_r * row_h,
                w=w,
                h=row_h,
                parent=tbl_id,
                style=f"text;strokeColor=#CBD5E1;fillColor={bg};align=left;verticalAlign=middle;spacingLeft=8;spacingRight=6;overflow=hidden;rotatable=0;whiteSpace=wrap;html=1;fontSize=11;fontColor=#0F172A;",
            )
        return tbl_id

    t_prod = make_table(
        "product (products.csv)",
        x=30,
        y=210,
        w=260,
        rows=[
            ("PK", "product_id", "STRING"),
            ("", "category", "STRING (8 ngành)"),
            ("", "list_price", "DOUBLE (> 0)"),
        ],
        hdr_color="#0369A1",
    )

    t_click = make_table(
        "click (clicks/*.jsonl)",
        x=415,
        y=25,
        w=320,
        rows=[
            ("PK", "event_id", "STRING (khử trùng)"),
            ("FK", "product_id", "STRING (nullable lỗi)"),
            ("", "user_id", "STRING"),
            ("", "session_id", "STRING (khóa phiên)"),
            ("", "event_time", "TIMESTAMP (UTC)"),
            ("", "ingest_time", "TIMESTAMP (UTC)"),
            ("", "event_type", "view | cart | purchase"),
            ("", "channel", "6 kênh quảng cáo"),
            ("", "device", "mobile | desktop | tablet"),
        ],
        hdr_color="#0B1F5C",
    )

    t_order = make_table(
        "order_item (order_items/*.csv)",
        x=415,
        y=335,
        w=320,
        rows=[
            ("PK", "order_id", "STRING"),
            ("PK", "line_id", "INTEGER"),
            ("FK", "product_id", "STRING"),
            ("", "session_id", "STRING (nối channel)"),
            ("", "user_id", "STRING"),
            ("", "order_time", "TIMESTAMP (UTC)"),
            ("", "qty / unit_price", "INT / DECIMAL(18,2)"),
            ("", "status", "completed|cancelled|refunded"),
        ],
        hdr_color="#15803D",
    )

    t_srv = make_table(
        "Tầng Serving & Đối chứng (Parquet)",
        x=885,
        y=165,
        w=345,
        rows=[
            ("F01", "f01_quality_summary", "Bảo toàn Raw/Clean/Q/Dup"),
            ("F02", "f02_funnel_daily / channel", "Phễu View → Cart → Buy"),
            ("F03", "f03_net_revenue_daily", "Doanh thu completed (100%)"),
            ("F04", "f04_top_low_conversion", "SP >= 100 views CR thấp"),
            ("F05", "f05_stream_clicks_5m", "Window 5p (UTC & UTC+7)"),
            ("GT", "ground_truth.json", "Đối soát độc lập 100%"),
        ],
        hdr_color="#6D28D9",
    )

    e_erd = "edgeStyle=orthogonalEdgeStyle;rounded=1;html=1;strokeColor=#0B1F5C;strokeWidth=1.8;fontSize=11;fontStyle=1;labelBackgroundColor=#FFFFFF;endArrow=classic;"
    b.add_edge(t_prod, t_click, value="1 : N (product_id)", style=e_erd, waypoints=[(350, 255), (350, 165)])
    b.add_edge(t_prod, t_order, value="1 : N (product_id)", style=e_erd, waypoints=[(350, 285), (350, 465)])
    b.add_edge(t_click, t_srv, value="F01, F02, F04, F05", style=e_erd, waypoints=[(810, 165), (810, 235)])
    b.add_edge(t_order, t_srv, value="F01, F03 (DECIMAL)", style=e_erd, waypoints=[(810, 465), (810, 315)])
    return b


# ==============================================================================
# 5. Biểu đồ Hoạt động UML Activity Swimlane F01 - F05 (Hình 3.1)
# ==============================================================================
def build_activity_diagram() -> DrawioBuilder:
    b = DrawioBuilder("Activity_Swimlane_F01_F05", width=1260, height=660)

    lane_s = "swimlane;startSize=36;fillColor=#E2E8F0;strokeColor=#334155;strokeWidth=1.8;fontSize=13;fontStyle=1;fontColor=#0B1F5C;"
    l1 = b.add_vertex("1. Nguồn dữ liệu & Producer", x=20, y=20, w=280, h=620, style=lane_s)
    l2 = b.add_vertex("2. Cụm xử lý PySpark 3.5.3 (F01 – F05)", x=300, y=20, w=630, h=620, style=lane_s)
    l3 = b.add_vertex("3. Lưu trữ HDFS/Parquet & Dashboard", x=930, y=20, w=310, h=620, style=lane_s)

    act_s = "rounded=1;whiteSpace=wrap;html=1;fillColor=#DBEAFE;strokeColor=#1D4ED8;strokeWidth=1.6;fontSize=11;fontColor=#0F172A;"
    act_ok = "rounded=1;whiteSpace=wrap;html=1;fillColor=#DCFCE7;strokeColor=#15803D;strokeWidth=1.6;fontSize=11;fontColor=#0F172A;"
    act_err = "rounded=1;whiteSpace=wrap;html=1;fillColor=#FEE2E2;strokeColor=#B91C1C;strokeWidth=1.6;fontSize=11;fontColor=#0F172A;"
    dec_s = "rhombus;whiteSpace=wrap;html=1;fillColor=#FEF3C7;strokeColor=#B45309;strokeWidth=1.6;fontSize=11;fontStyle=1;fontColor=#0F172A;"

    start_n = b.add_vertex("", x=122, y=62, w=36, h=36, parent=l1, style="ellipse;html=1;fillColor=#0B1F5C;strokeColor=#0B1F5C;")
    a_gen = b.add_vertex("Sinh / Nạp Raw Data\n(click JSONL, order CSV, product CSV)", x=35, y=126, w=210, h=64, parent=l1, style=act_s)
    a_rep = b.add_vertex("Stream Replay (>=100 ev/s)\nSắp theo ingest_time (2% late)", x=35, y=462, w=210, h=64, parent=l1, style=act_s)

    a_chk = b.add_vertex("F01: Đọc PERMISSIVE + Check Null,\nMiền giá trị & Broadcast FK Product", x=40, y=62, w=250, h=60, parent=l2, style=act_s)
    d_val = b.add_vertex("Hợp lệ?", x=115, y=150, w=100, h=66, parent=l2, style=dec_s)
    a_win = b.add_vertex("Window Khử trùng (event_id / order+line)\nsắp xếp ingest_ts ASC → gán _rn", x=30, y=248, w=270, h=58, parent=l2, style=act_s)
    d_rn = b.add_vertex("_rn == 1?", x=115, y=336, w=100, h=66, parent=l2, style=dec_s)

    a_f02 = b.add_vertex("F02-F04: Đọc lại Clean Parquet\nFunnel + Revenue DECIMAL + Top F04", x=350, y=268, w=250, h=68, parent=l2, style=act_ok)
    a_f05 = b.add_vertex("F05 Streaming: withWatermark(10p)\n+ dropDuplicates + Window 5 phút", x=30, y=462, w=270, h=64, parent=l2, style=act_s)
    a_fb = b.add_vertex("foreachBatch Idempotent\n+ Lưu Checkpoint (không nhân đôi)", x=350, y=462, w=250, h=64, parent=l2, style=act_ok)

    s_q = b.add_vertex("Ghi Quarantine Parquet\n(kèm error_reason)", x=45, y=152, w=220, h=58, parent=l3, style=act_err)
    s_dup = b.add_vertex("Đếm / Tách Duplicate (_rn > 1)\n(Không tính trùng doanh thu)", x=45, y=338, w=220, h=58, parent=l3, style=act_err)
    s_cln = b.add_vertex("Ghi Clean Parquet Snappy\n(partitionBy event_date/order_date)", x=45, y=246, w=220, h=58, parent=l3, style=act_ok)
    s_srv = b.add_vertex("Ghi tầng Serving & Đối soát\n100% ground_truth.json", x=45, y=428, w=220, h=58, parent=l3, style=act_ok)
    s_ui = b.add_vertex("Streamlit Dashboard (UTC+7)\nHiển thị KPI, Funnel, F03-F05", x=45, y=508, w=220, h=56, parent=l3, style=act_s)
    end_n = b.add_vertex("", x=137, y=578, w=36, h=30, parent=l3, style="ellipse;shape=doubleEllipse;html=1;fillColor=#0B1F5C;strokeColor=#0B1F5C;")

    e_std = "edgeStyle=orthogonalEdgeStyle;rounded=1;html=1;strokeColor=#334155;strokeWidth=1.6;endArrow=classic;fontSize=10;fontStyle=1;labelBackgroundColor=#FFFFFF;"
    b.add_edge(start_n, a_gen, style=e_std)
    b.add_edge(a_gen, a_chk, style=e_std, waypoints=[(280, 158), (280, 92)])
    b.add_edge(a_gen, a_rep, style=e_std)
    b.add_edge(a_chk, d_val, style=e_std)
    b.add_edge(d_val, s_q, value="Không (Lỗi)", style=e_std)
    b.add_edge(d_val, a_win, value="Có", style=e_std)
    b.add_edge(a_win, d_rn, style=e_std)
    b.add_edge(d_rn, s_dup, value="Không (Trùng)", style=e_std)
    b.add_edge(d_rn, s_cln, value="Có (Clean)", style=e_std, waypoints=[(465, 435), (948, 435), (948, 295)])
    b.add_edge(s_cln, a_f02, value="Read-back", style=e_std, waypoints=[(915, 295), (915, 322)])
    b.add_edge(a_f02, s_srv, style=e_std, waypoints=[(915, 322), (915, 457)])
    b.add_edge(a_rep, a_f05, style=e_std)
    b.add_edge(a_f05, a_fb, style=e_std)
    b.add_edge(a_fb, s_srv, style=e_std, waypoints=[(915, 514), (915, 477)])
    b.add_edge(s_srv, s_ui, style=e_std)
    b.add_edge(s_ui, end_n, style=e_std)
    return b


# ==============================================================================
# Bộ kết xuất SVG trực tiếp từ XML <mxfile> của Draw.io -> PNG @2x via Edge CDP
# ==============================================================================
def _parse_style(style_str: str) -> Dict[str, str]:
    res: Dict[str, str] = {}
    for part in style_str.split(";"):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            k, v = part.split("=", 1)
            res[k] = v
        else:
            res[part] = "1"
    return res


def _clean_text_lines(val: str) -> List[Tuple[str, bool, bool]]:
    """Tách chuỗi HTML nhẹ (<br/>, <b>, <i>) thành danh sách (text, bold, italic)."""
    if not val:
        return []
    txt = val.replace("<br/>", "\n").replace("<br>", "\n").replace("<hr/>", "\n").replace("<hr>", "\n")
    lines_out: List[Tuple[str, bool, bool]] = []
    for raw_line in txt.split("\n"):
        is_b = "<b>" in raw_line
        is_i = "<i>" in raw_line
        clean = re.sub(r"</?(b|i|u|span)[^>]*>", "", raw_line)
        clean = html_lib.unescape(clean).strip()
        if clean:
            lines_out.append((clean, is_b, is_i))
    return lines_out


def _box_center(box: Tuple[float, float, float, float]) -> Tuple[float, float]:
    return (box[0] + box[2] / 2.0, box[1] + box[3] / 2.0)


def _clip_to_rect(cx: float, cy: float, px: float, py: float, box: Tuple[float, float, float, float]) -> Tuple[float, float]:
    """Tìm giao điểm đoạn nối tâm (cx,cy)->(px,py) với viền hình chữ nhật box=(x,y,w,h)."""
    x, y, w, h = box
    dx, dy = px - cx, py - cy
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return cx, cy
    tx = (w / 2.0) / abs(dx) if abs(dx) > 1e-6 else 1e9
    ty = (h / 2.0) / abs(dy) if abs(dy) > 1e-6 else 1e9
    t = min(tx, ty)
    return cx + dx * t, cy + dy * t


def _drawio_xml_to_svg(xml_str: str) -> Tuple[str, int, int]:
    """Chuyển trực tiếp cây mxCell trong .drawio XML thành SVG vector sắc nét chuẩn Draw.io."""
    root_el = ET.fromstring(xml_str)
    model = root_el.find(".//mxGraphModel")
    width = int(model.attrib.get("pageWidth", "1200"))
    height = int(model.attrib.get("pageHeight", "680"))

    cells = {c.attrib["id"]: c for c in model.findall(".//mxCell") if "id" in c.attrib}

    # Tính tọa độ tuyệt đối của từng vertex (cộng dồn tọa độ cha cho swimlane/table)
    abs_boxes: Dict[str, Tuple[float, float, float, float]] = {}

    def get_abs_box(cid: str) -> Tuple[float, float, float, float]:
        if cid in abs_boxes:
            return abs_boxes[cid]
        c = cells[cid]
        geom = c.find("mxGeometry")
        x = float(geom.attrib.get("x", "0")) if geom is not None else 0.0
        y = float(geom.attrib.get("y", "0")) if geom is not None else 0.0
        w = float(geom.attrib.get("width", "100")) if geom is not None else 100.0
        h = float(geom.attrib.get("height", "50")) if geom is not None else 50.0
        parent_id = c.attrib.get("parent", "1")
        if parent_id in cells and parent_id not in ("0", "1"):
            px, py, _, _ = get_abs_box(parent_id)
            x += px
            y += py
        abs_boxes[cid] = (x, y, w, h)
        return abs_boxes[cid]

    vertices = [c for c in cells.values() if c.attrib.get("vertex") == "1"]
    edges = [c for c in cells.values() if c.attrib.get("edge") == "1"]
    for v in vertices:
        get_abs_box(v.attrib["id"])

    svg_parts: List[str] = [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{width}" height="{height}" viewBox="0 0 {width} {height}">',
        "<defs>",
        '<marker id="arrow-solid" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">',
        '<path d="M 0 1 L 10 5 L 0 9 z" fill="#334155"/></marker>',
        '<marker id="arrow-open" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse">',
        '<path d="M 1 1 L 9 5 L 1 9" fill="none" stroke="#B45309" stroke-width="1.8"/></marker>',
        "</defs>",
        f'<rect x="0" y="0" width="{width}" height="{height}" fill="#FFFFFF"/>',
    ]

    # 1. Vẽ toàn bộ Vertex theo đúng thứ tự z-order trong XML
    for v in vertices:
        cid = v.attrib["id"]
        x, y, w, h = abs_boxes[cid]
        st = _parse_style(v.attrib.get("style", ""))
        val = v.attrib.get("value", "")
        fill = st.get("fillColor", "#FFFFFF")
        stroke = st.get("strokeColor", "#334155")
        sw = st.get("strokeWidth", "1.5")
        font_color = st.get("fontColor", "#0F172A")
        font_size = float(st.get("fontSize", "12"))
        is_dashed = st.get("dashed") == "1"
        dash_attr = ' stroke-dasharray="6,4"' if is_dashed else ""
        shape = st.get("shape", "")

        if shape == "umlActor":
            cx = x + w / 2.0
            r_head = w * 0.28
            hy = y + r_head + 2
            svg_parts.append(
                f'<circle cx="{cx}" cy="{hy}" r="{r_head}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
            body_top = hy + r_head
            body_bot = y + h * 0.65
            arm_y = body_top + (body_bot - body_top) * 0.35
            svg_parts.append(
                f'<line x1="{cx}" y1="{body_top}" x2="{cx}" y2="{body_bot}" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<line x1="{x + 2}" y1="{arm_y}" x2="{x + w - 2}" y2="{arm_y}" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<line x1="{cx}" y1="{body_bot}" x2="{x + 4}" y2="{y + h - 4}" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<line x1="{cx}" y1="{body_bot}" x2="{x + w - 4}" y2="{y + h - 4}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
            lines = _clean_text_lines(val)
            for idx_l, (line_t, _, _) in enumerate(lines):
                svg_parts.append(
                    f'<text x="{cx}" y="{y + h + 16 + idx_l * 15}" text-anchor="middle" '
                    f'font-family="Segoe UI, Arial, sans-serif" font-size="{font_size}" font-weight="700" fill="{font_color}">'
                    f'{html_lib.escape(line_t)}</text>'
                )
            continue

        if shape == "doubleEllipse":
            cx, cy = x + w / 2.0, y + h / 2.0
            svg_parts.append(
                f'<ellipse cx="{cx}" cy="{cy}" rx="{w/2}" ry="{h/2}" fill="#FFFFFF" stroke="{stroke}" stroke-width="2"/>'
                f'<ellipse cx="{cx}" cy="{cy}" rx="{w/2 - 5}" ry="{h/2 - 5}" fill="{fill}" stroke="{stroke}" stroke-width="1"/>'
            )
            continue

        if "ellipse" in st:
            cx, cy = x + w / 2.0, y + h / 2.0
            svg_parts.append(
                f'<ellipse cx="{cx}" cy="{cy}" rx="{w/2}" ry="{h/2}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
        elif "rhombus" in st:
            pts = f"{x+w/2},{y} {x+w},{y+h/2} {x+w/2},{y+h} {x},{y+h/2}"
            svg_parts.append(
                f'<polygon points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
        elif shape == "cylinder3":
            cap = 11.0
            svg_parts.append(
                f'<path d="M {x} {y+cap} L {x} {y+h-cap} A {w/2} {cap} 0 0 0 {x+w} {y+h-cap} L {x+w} {y+cap} Z" '
                f'fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<ellipse cx="{x+w/2}" cy="{y+cap}" rx="{w/2}" ry="{cap}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
        elif shape == "note":
            fold = 16
            pts = f"{x},{y} {x+w-fold},{y} {x+w},{y+fold} {x+w},{y+h} {x},{y+h}"
            svg_parts.append(
                f'<polygon points="{pts}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<polyline points="{x+w-fold},{y} {x+w-fold},{y+fold} {x+w},{y+fold}" fill="none" stroke="{stroke}" stroke-width="{sw}"/>'
            )
        elif "swimlane" in st:
            start_sz = float(st.get("startSize", "34"))
            svg_parts.append(
                f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="4" fill="#FFFFFF" stroke="{stroke}" stroke-width="{sw}"/>'
                f'<rect x="{x}" y="{y}" width="{w}" height="{start_sz}" rx="4" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"/>'
            )
            title_lines = _clean_text_lines(val)
            for idx_l, (lt, _, _) in enumerate(title_lines):
                svg_parts.append(
                    f'<text x="{x+w/2}" y="{y + start_sz/2 + 4 + idx_l*14}" text-anchor="middle" '
                    f'font-family="Segoe UI, Arial, sans-serif" font-size="{font_size}" font-weight="700" fill="{font_color}">'
                    f'{html_lib.escape(lt)}</text>'
                )
            continue
        else:
            rx = "8" if st.get("rounded") == "1" else "2"
            svg_parts.append(
                f'<rect x="{x}" y="{y}" width="{w}" height="{h}" rx="{rx}" fill="{fill}" stroke="{stroke}" stroke-width="{sw}"{dash_attr}/>'
            )

        # Vẽ chữ bên trong box
        lines = _clean_text_lines(val)
        if not lines:
            continue
        valign = st.get("verticalAlign", "middle")
        align = st.get("align", "center")
        line_h = font_size + 4.5
        if valign == "top":
            start_ty = y + 18 + float(st.get("spacingTop", "0"))
        else:
            total_th = len(lines) * line_h
            # Dịch chữ xuống 8px đối với hình trụ cylinder3 để không chạm mép elip phía trên
            cy_offset = 8.0 if shape == "cylinder3" else 0.0
            start_ty = y + cy_offset + (h - total_th) / 2.0 + font_size * 0.85

        tx = x + 8 if align == "left" else x + w / 2.0
        anchor = "start" if align == "left" else "middle"
        base_bold = st.get("fontStyle") == "1"
        for idx_l, (lt, is_b, is_i) in enumerate(lines):
            fw = "700" if (base_bold or is_b) else "400"
            fs = "italic" if is_i else "normal"
            svg_parts.append(
                f'<text x="{tx}" y="{start_ty + idx_l * line_h}" text-anchor="{anchor}" '
                f'font-family="Segoe UI, Arial, sans-serif" font-size="{font_size}" font-weight="{fw}" font-style="{fs}" fill="{font_color}">'
                f'{html_lib.escape(lt)}</text>'
            )

    # 2. Vẽ toàn bộ Edges (đường nối + mũi tên + nhãn)
    for e in edges:
        src_id = e.attrib.get("source")
        tgt_id = e.attrib.get("target")
        if src_id not in abs_boxes or tgt_id not in abs_boxes:
            continue
        sb = abs_boxes[src_id]
        tb = abs_boxes[tgt_id]
        st = _parse_style(e.attrib.get("style", ""))
        stroke = st.get("strokeColor", "#334155")
        sw = st.get("strokeWidth", "1.6")
        is_dashed = st.get("dashed") == "1"
        dash_attr = ' stroke-dasharray="6,4"' if is_dashed else ""
        end_arrow = st.get("endArrow", "classic")
        marker_attr = ""
        if end_arrow == "open":
            marker_attr = ' marker-end="url(#arrow-open)"'
        elif end_arrow != "none":
            marker_attr = ' marker-end="url(#arrow-solid)"'

        scx, scy = _box_center(sb)
        tcx, tcy = _box_center(tb)
        geom = e.find("mxGeometry")
        wpts: List[Tuple[float, float]] = []
        if geom is not None:
            for mp in geom.findall(".//mxPoint"):
                wpts.append((float(mp.attrib["x"]), float(mp.attrib["y"])))

        first_target = wpts[0] if wpts else (tcx, tcy)
        last_source = wpts[-1] if wpts else (scx, scy)
        p_start = _clip_to_rect(scx, scy, first_target[0], first_target[1], sb)
        p_end = _clip_to_rect(tcx, tcy, last_source[0], last_source[1], tb)

        pts = [p_start] + wpts + [p_end]
        pts_str = " ".join(f"{px:.1f},{py:.1f}" for px, py in pts)
        svg_parts.append(
            f'<polyline points="{pts_str}" fill="none" stroke="{stroke}" stroke-width="{sw}"{dash_attr}{marker_attr}/>'
        )

        # Nhãn cạnh (nếu có)
        val = e.attrib.get("value", "")
        if val:
            label_clean = html_lib.unescape(val)
            mid_idx = len(pts) // 2
            mx_p = (pts[mid_idx - 1][0] + pts[mid_idx][0]) / 2.0
            my_p = (pts[mid_idx - 1][1] + pts[mid_idx][1]) / 2.0
            tw = max(48, len(label_clean) * 6.8 + 10)
            svg_parts.append(
                f'<rect x="{mx_p - tw/2:.1f}" y="{my_p - 10:.1f}" width="{tw:.1f}" height="18" rx="3" fill="#FFFFFF" opacity="0.92"/>'
                f'<text x="{mx_p:.1f}" y="{my_p + 3:.1f}" text-anchor="middle" '
                f'font-family="Segoe UI, Arial, sans-serif" font-size="10.5" font-weight="600" fill="{stroke}">'
                f'{html_lib.escape(label_clean)}</text>'
            )

    svg_parts.append("</svg>")
    return "\n".join(svg_parts), width, height


def _find_edge_exe() -> Path:
    candidates = [
        Path(r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"),
        Path(r"C:\Program Files\Microsoft Edge\Application\msedge.exe"),
    ]
    for p in candidates:
        if p.exists():
            return p
    raise FileNotFoundError("Khong tim thay Microsoft Edge tren may!")


def _render_drawio_list_to_png(jobs: List[Tuple[Path, Path]]) -> None:
    """Render danh sách file .drawio -> SVG -> PNG @2x thông qua Microsoft Edge Headless CDP."""
    edge_exe = _find_edge_exe()
    tmp_dir = Path(tempfile.mkdtemp(prefix="cs330_drawio_"))
    port = 9232

    proc = subprocess.Popen(
        [
            str(edge_exe),
            "--headless=new",
            "--disable-gpu",
            f"--remote-debugging-port={port}",
            "--remote-allow-origins=*",
            f"--user-data-dir={tmp_dir}",
            "--no-first-run",
            "--no-default-browser-check",
            "--disable-sync",
            "--inprivate",
            "about:blank",
        ],
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
    )

    try:
        ws_url = None
        for _ in range(30):
            try:
                with urllib.request.urlopen(f"http://127.0.0.1:{port}/json", timeout=2) as resp:
                    targets = json.loads(resp.read().decode("utf-8"))
                pages = [t for t in targets if t.get("type") == "page"]
                if pages:
                    ws_url = pages[0]["webSocketDebuggerUrl"]
                    break
            except Exception:
                time.sleep(0.25)

        if not ws_url:
            raise RuntimeError("Khong ket noi duoc CDP cua Edge Headless!")

        ws = websocket.create_connection(ws_url, timeout=30)
        msg_id = 0

        def cdp(method: str, params: dict) -> dict:
            nonlocal msg_id
            msg_id += 1
            ws.send(json.dumps({"id": msg_id, "method": method, "params": params}))
            while True:
                obj = json.loads(ws.recv())
                if obj.get("id") == msg_id:
                    if "error" in obj:
                        raise RuntimeError(f"CDP error {method}: {obj['error']}")
                    return obj.get("result", {})

        cdp("Page.enable", {})

        for drawio_path, png_path in jobs:
            xml_str = drawio_path.read_text(encoding="utf-8")
            svg_markup, w, h = _drawio_xml_to_svg(xml_str)
            html_file = tmp_dir / f"{drawio_path.stem}.html"
            html_file.write_text(
                f'<!DOCTYPE html><html><head><meta charset="utf-8"/></head>'
                f'<body style="margin:0;padding:0;background:#fff;">{svg_markup}</body></html>',
                encoding="utf-8",
            )
            cdp(
                "Emulation.setDeviceMetricsOverride",
                {"width": w, "height": h, "deviceScaleFactor": 2, "mobile": False},
            )
            cdp("Page.navigate", {"url": html_file.as_uri()})
            time.sleep(0.35)
            shot = cdp(
                "Page.captureScreenshot",
                {
                    "format": "png",
                    "clip": {"x": 0, "y": 0, "width": w, "height": h, "scale": 2},
                    "captureBeyondViewport": True,
                },
            )
            png_path.parent.mkdir(parents=True, exist_ok=True)
            png_path.write_bytes(base64.b64decode(shot["data"]))
            print(f"  [OK] Render Draw.io -> {png_path.name} ({w}x{h} @2x)")

        ws.close()
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except Exception:
            proc.kill()
        shutil.rmtree(tmp_dir, ignore_errors=True)


def main() -> None:
    diag_dir = PROJECT_ROOT / "docs" / "diagrams"
    fig_dir = PROJECT_ROOT / "reports" / "figures"
    diag_dir.mkdir(parents=True, exist_ok=True)
    fig_dir.mkdir(parents=True, exist_ok=True)

    specs = [
        ("01_usecase_diagram.drawio", "fig_1_1_usecase.png", build_usecase_diagram()),
        ("02_functional_tree.drawio", "fig_1_2_functional_tree.png", build_functional_tree()),
        ("03_pipeline_architecture.drawio", "fig_2_1_architecture.png", build_architecture_diagram()),
        ("04_data_schema_erd.drawio", "fig_2_2_erd_schema.png", build_erd_schema()),
        ("05_activity_f01_f05.drawio", "fig_3_1_activity_pipeline.png", build_activity_diagram()),
    ]

    jobs: List[Tuple[Path, Path]] = []
    for drawio_name, png_name, builder in specs:
        dp = diag_dir / drawio_name
        pp = fig_dir / png_name
        dp.write_text(builder.to_xml_string(), encoding="utf-8")
        print(f"[XML] Da ghi file nguon Draw.io: {dp}")
        jobs.append((dp, pp))

    _render_drawio_list_to_png(jobs)
    print("============================================================")
    print("[OK] Hoan tat 5 so do Draw.io (.drawio + .png) tai docs/diagrams/ va reports/figures/")
    print("============================================================")


if __name__ == "__main__":
    main()
