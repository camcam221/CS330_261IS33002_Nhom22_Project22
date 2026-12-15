"""
Trình xuất bộ 14 Slide Thuyết trình PowerPoint (.pptx) tỉ lệ Widescreen 16:9
cho Đồ án CS330 - Dữ liệu lớn (Nhóm 22 - Lớp 261IS33002 - Đề tài 22).

Toàn bộ bảng số liệu S/M/L, Streaming, đồ thị 300 DPI, sơ đồ Draw.io và ảnh chụp
chạy thực tế được nạp trực tiếp từ kết quả thực nghiệm của dự án, kèm Speaker Notes
chi tiết cho từng slide để thuyết trình và trả lời vấn đáp.
"""

import json
import sys
from pathlib import Path
from typing import List, Tuple

_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.common.config_loader import PROJECT_ROOT

# Bảng màu chuẩn học thuật ĐH Thăng Long (Navy + Red + Slate)
NAVY = RGBColor(11, 31, 92)      # #0B1F5C
RED = RGBColor(217, 38, 28)      # #D9261C
BLUE = RGBColor(29, 78, 216)     # #1D4ED8
TEAL = RGBColor(15, 118, 110)    # #0F766E
DARK = RGBColor(15, 23, 42)      # #0F172A
MUTED = RGBColor(71, 85, 105)    # #475569
LIGHT_BG = RGBColor(248, 250, 252)
CARD_BG = RGBColor(239, 246, 255)
BORDER = RGBColor(203, 213, 225)
WHITE = RGBColor(255, 255, 255)
GREEN = RGBColor(21, 128, 61)
ORANGE = RGBColor(194, 65, 12)

FONT_NAME = "Segoe UI"


def _add_notes(slide, notes_text: str) -> None:
    ns = slide.notes_slide
    tf = ns.notes_text_frame
    tf.text = notes_text


def _add_chrome(slide, title: str, subtitle: str, page_num: int, total_pages: int, logo_path: Path) -> None:
    """Vẽ header bar, thanh nhấn đỏ TLU, logo và footer cho các slide nội dung."""
    # Nền tổng thể trắng sạch
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = WHITE

    # Thanh top bar xanh navy mỏng
    top_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.12))
    top_bar.fill.solid()
    top_bar.fill.fore_color.rgb = NAVY
    top_bar.line.fill.background()

    # Đường gạch nhấn đỏ bên trái tiêu đề
    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(0.28), Inches(0.1), Inches(0.72))
    accent.fill.solid()
    accent.fill.fore_color.rgb = RED
    accent.line.fill.background()

    # Tiêu đề & phụ đề
    tb = slide.shapes.add_textbox(Inches(0.65), Inches(0.22), Inches(11.3), Inches(0.85))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = title
    p1.font.name = FONT_NAME
    p1.font.size = Pt(22)
    p1.font.bold = True
    p1.font.color.rgb = NAVY

    p2 = tf.add_paragraph()
    p2.text = subtitle
    p2.font.name = FONT_NAME
    p2.font.size = Pt(12.5)
    p2.font.color.rgb = MUTED

    # Logo nhỏ góc phải trên
    if logo_path.exists():
        slide.shapes.add_picture(str(logo_path), Inches(12.35), Inches(0.24), height=Inches(0.68))

    # Đường phân cách header
    sep = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.45), Inches(1.12), Inches(12.43), Inches(0.02))
    sep.fill.solid()
    sep.fill.fore_color.rgb = BORDER
    sep.line.fill.background()

    # Footer
    ft = slide.shapes.add_textbox(Inches(0.45), Inches(7.12), Inches(10.5), Inches(0.3))
    p_ft = ft.text_frame.paragraphs[0]
    p_ft.text = "CS330 - Dữ liệu lớn (Big Data) | Trường Đại học Thăng Long | Lớp 261IS33002 – Nhóm 22 – Đề tài 22"
    p_ft.font.name = FONT_NAME
    p_ft.font.size = Pt(10)
    p_ft.font.color.rgb = MUTED

    pg = slide.shapes.add_textbox(Inches(11.5), Inches(7.12), Inches(1.38), Inches(0.3))
    p_pg = pg.text_frame.paragraphs[0]
    p_pg.alignment = PP_ALIGN.RIGHT
    p_pg.text = f"{page_num} / {total_pages}"
    p_pg.font.name = FONT_NAME
    p_pg.font.size = Pt(10.5)
    p_pg.font.bold = True
    p_pg.font.color.rgb = NAVY


def _add_card(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    title: str,
    bullets: List[str],
    fill_color: RGBColor = LIGHT_BG,
    border_color: RGBColor = BORDER,
    title_color: RGBColor = NAVY,
    font_size: float = 13.0,
) -> None:
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    box.adjustments[0] = 0.04
    box.fill.solid()
    box.fill.fore_color.rgb = fill_color
    box.line.color.rgb = border_color
    box.line.width = Pt(1.2)

    tf = box.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.16)
    tf.margin_top = Inches(0.12)
    tf.margin_bottom = Inches(0.10)

    p0 = tf.paragraphs[0]
    p0.text = title
    p0.font.name = FONT_NAME
    p0.font.size = Pt(font_size + 1.5)
    p0.font.bold = True
    p0.font.color.rgb = title_color
    p0.space_after = Pt(6)

    for b in bullets:
        pb = tf.add_paragraph()
        pb.text = f"• {b}"
        pb.font.name = FONT_NAME
        pb.font.size = Pt(font_size)
        pb.font.color.rgb = DARK
        pb.space_after = Pt(4)


def _add_table(
    slide,
    x: float,
    y: float,
    w: float,
    h: float,
    headers: List[str],
    rows: List[List[str]],
    col_widths_in: List[float],
    right_cols: set = None,
    font_size: float = 11.5,
) -> None:
    right_cols = right_cols or set()
    tbl_shape = slide.shapes.add_table(1 + len(rows), len(headers), Inches(x), Inches(y), Inches(w), Inches(h))
    tbl = tbl_shape.table
    for ci, cw in enumerate(col_widths_in):
        tbl.columns[ci].width = Inches(cw)

    for ci, h_txt in enumerate(headers):
        cell = tbl.cell(0, ci)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.text = h_txt
        p.font.name = FONT_NAME
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = WHITE

    for ri, rvals in enumerate(rows):
        bg_c = LIGHT_BG if ri % 2 == 1 else WHITE
        for ci, val in enumerate(rvals):
            cell = tbl.cell(ri + 1, ci)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg_c
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if ci in right_cols else PP_ALIGN.LEFT
            p.text = str(val)
            p.font.name = FONT_NAME
            p.font.size = Pt(font_size)
            p.font.color.rgb = DARK


def build_slides(out_pptx: Path) -> None:
    bench = json.loads((PROJECT_ROOT / "reports" / "benchmark_results.json").read_text(encoding="utf-8"))
    f02_ch = pd.read_parquet(PROJECT_ROOT / "data_lake" / "serving" / "f02_funnel_by_channel").sort_values(
        "overall_conversion_rate", ascending=False
    )
    fig_dir = PROJECT_ROOT / "reports" / "figures"
    logo_path = PROJECT_ROOT / "docs" / "assets" / "tlu_logo.png"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    total_slides = 14

    # --------------------------------------------------------------------------
    # Slide 1: Trang bìa
    # --------------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    s1.background.fill.solid()
    s1.background.fill.fore_color.rgb = NAVY

    band = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(5.85), Inches(13.333), Inches(1.65))
    band.fill.solid()
    band.fill.fore_color.rgb = RGBColor(8, 22, 68)
    band.line.fill.background()

    red_line = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(2.25), Inches(1.4), Inches(0.08))
    red_line.fill.solid()
    red_line.fill.fore_color.rgb = RED
    red_line.line.fill.background()

    if logo_path.exists():
        # Hộp trắng nhỏ bo góc làm nổi logo TLU
        lg_bg = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.35), Inches(0.55), Inches(1.25), Inches(1.25))
        lg_bg.fill.solid()
        lg_bg.fill.fore_color.rgb = WHITE
        lg_bg.line.fill.background()
        s1.shapes.add_picture(str(logo_path), Inches(11.48), Inches(0.66), height=Inches(1.03))

    tb1 = s1.shapes.add_textbox(Inches(0.85), Inches(0.75), Inches(10.2), Inches(1.4))
    p = tb1.text_frame.paragraphs[0]
    p.text = "TRƯỜNG ĐẠI HỌC THĂNG LONG | HỌC PHẦN CS330 – DỮ LIỆU LỚN"
    p.font.name = FONT_NAME
    p.font.size = Pt(15)
    p.font.bold = True
    p.font.color.rgb = RGBColor(147, 197, 253)

    p2 = tb1.text_frame.add_paragraph()
    p2.text = "BÁO CÁO BÀI TẬP LỚN – ĐỀ TÀI SỐ 22"
    p2.font.name = FONT_NAME
    p2.font.size = Pt(20)
    p2.font.bold = True
    p2.font.color.rgb = WHITE

    tb_main = s1.shapes.add_textbox(Inches(0.85), Inches(2.55), Inches(11.6), Inches(2.8))
    tf_m = tb_main.text_frame
    tf_m.word_wrap = True
    pm = tf_m.paragraphs[0]
    pm.text = "PHÂN TÍCH HÀNH VI MUA SẮM ĐA KÊNH"
    pm.font.name = FONT_NAME
    pm.font.size = Pt(38)
    pm.font.bold = True
    pm.font.color.rgb = WHITE

    pm2 = tf_m.add_paragraph()
    pm2.text = "Thiết kế Data Pipeline mở rộng trên nền tảng PySpark 3.5, HDFS Parquet, Kafka & Streamlit"
    pm2.font.name = FONT_NAME
    pm2.font.size = Pt(18)
    pm2.font.color.rgb = RGBColor(226, 232, 240)

    tb_info = s1.shapes.add_textbox(Inches(0.85), Inches(6.05), Inches(11.8), Inches(1.2))
    ti = tb_info.text_frame
    pi = ti.paragraphs[0]
    pi.text = "Lớp học phần: 261IS33002  |  Nhóm thực hiện: Nhóm 22  |  Sinh viên: Lê Hải Nam – MSV: A50403"
    pi.font.name = FONT_NAME
    pi.font.size = Pt(15)
    pi.font.bold = True
    pi.font.color.rgb = WHITE
    pi2 = ti.add_paragraph()
    pi2.text = "Hà Nội – 2026"
    pi2.font.name = FONT_NAME
    pi2.font.size = Pt(13)
    pi2.font.color.rgb = RGBColor(203, 213, 225)

    _add_notes(
        s1,
        "Em xin kính chào thầy/cô. Em đại diện Nhóm 22 lớp 261IS33002 trình bày Đồ án CS330 Đề tài 22: Phân tích hành vi mua sắm đa kênh bằng Data Pipeline PySpark, HDFS Parquet và Spark Structured Streaming.",
    )

    # --------------------------------------------------------------------------
    # Slide 2: Bối cảnh, Tác nhân & Use Case
    # --------------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    _add_chrome(s2, "1. Bối cảnh Bài toán, Tác nhân & Sơ đồ Use Case", "Tập trung xây dựng Data Pipeline mở rộng thay cho web bán hàng thông thường", 2, total_slides, logo_path)
    _add_card(
        s2, 0.45, 1.35, 4.35, 5.55,
        "Câu hỏi nghiệp vụ & Tác nhân",
        [
            "Marketing: Khách rời bỏ ở bước nào trong phễu View → Cart → Purchase? Kênh nào (email, google_ads, tiktok_ads...) hiệu quả nhất?",
            "Quản lý Kinh doanh: Doanh thu thuần thực thu (chỉ tính completed, bỏ cancelled/refunded) và sản phẩm xem nhiều (>=100 views) nhưng mua ít?",
            "Kỹ sư Dữ liệu: Vận hành Pipeline F01–F05, kiểm toán làm sạch & đối soát 100% Ground Truth.",
        ],
        font_size=12.5,
    )
    s2.shapes.add_picture(str(fig_dir / "fig_1_1_usecase.png"), Inches(4.95), Inches(1.32), width=Inches(7.9))
    _add_notes(s2, "Nhấn mạnh đề bài yêu cầu Data Pipeline phục vụ Quản lý Kinh doanh & Marketing trả lời 3 bài toán cốt lõi: Funnel, Doanh thu thuần hoàn tất, và Top SP xem nhiều mua ít.")

    # --------------------------------------------------------------------------
    # Slide 3: Phân tích 5V & Chuỗi chuyển đổi Giá trị
    # --------------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    _add_chrome(s3, "2. Đặc trưng 5V của Dữ liệu lớn & Chuỗi Giá trị", "Mô hình Data → Insight → Decision → Value trong Đề tài 22", 3, total_slides, logo_path)
    _add_table(
        s3, 0.45, 1.35, 12.43, 3.85,
        ["Đặc trưng 5V", "Biểu hiện thực tế ở Đề tài 22", "Giải pháp kỹ thuật tương ứng"],
        [
            ["Volume (Khối lượng)", "Quy mô L đạt 10.000.000 clicks, 100.000 users, 10.000 SP, 424.656 order_items (~2,17 GB thô).", "Sinh theo lô NumPy, nén Snappy Parquet (giảm 4,86x), xử lý song song PySpark 3.5."],
            ["Velocity (Tốc độ)", "Phát lại luồng sự kiện >= 100 ev/s (đo tới 300 ev/s), chứa 2% dữ liệu đến muộn 3–20 phút.", "Kafka KRaft / File Stream + Spark Structured Streaming Window 5p + Watermark 10p."],
            ["Variety (Đa dạng)", "Kết hợp 3 định dạng: click (JSON Lines), order_item (CSV), product (CSV) & JSON đối chứng.", "Đọc bằng StructType tường minh, chuẩn hóa Schema Parquet tầng Clean/Serving."],
            ["Veracity (Tin cậy)", "Tiêm 1% trùng lặp, 1% thiếu product_id, ~0,2% sai miền/khóa ngoại, đơn hủy/hoàn tiền.", "Phân loại loại trừ nhau F01 vào Quarantine kèm error_reason, khớp 100% GT."],
            ["Value (Giá trị)", "Tìm nút thắt phễu chuyển đổi, sản phẩm kén mua và kênh sinh lời cao nhất.", "Dashboard Streamlit 5 Tab tương tác lọc theo Ngày (UTC+7) & Kênh quảng cáo."],
        ],
        [2.3, 5.2, 4.93],
        font_size=12.0,
    )
    _add_card(
        s3, 0.45, 5.4, 12.43, 1.48,
        "Chuỗi chuyển đổi giá trị: Data → Insight → Decision → Value",
        [
            "Dữ liệu thô 90 ngày (UTC) → Làm sạch loại bỏ rác & sai số float → Tính Funnel/Doanh thu/Top F04 → Hỗ trợ cắt giảm ngân sách kênh chuyển đổi thấp & tối ưu trang sản phẩm hot kén mua.",
        ],
        fill_color=CARD_BG, border_color=BLUE, font_size=12.5,
    )
    _add_notes(s3, "Thầy hay hỏi 5V gắn với đề tài của em ở đâu: trích ngay con số 10 triệu clicks (2.17 GB), tốc độ >=100 ev/s + 2% late events, 3 bảng JSONL+CSV, 1% dup/1% null vào Quarantine.")

    # --------------------------------------------------------------------------
    # Slide 4: Kiến trúc Tổng thể Pipeline
    # --------------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    _add_chrome(s4, "3. Kiến trúc Data Pipeline Tổng thể (Nguồn → Đích)", "Phân tầng HDFS Data Lake: Raw → Clean / Quarantine → Serving + Streaming F05", 4, total_slides, logo_path)
    s4.shapes.add_picture(str(fig_dir / "fig_2_1_architecture.png"), Inches(0.5), Inches(1.28), width=Inches(12.3))
    _add_card(
        s4, 0.5, 6.22, 12.3, 0.78,
        "Nguyên tắc kiến trúc: Bắt buộc đọc ngược lại từ kho Clean Parquet",
        ["Mọi bảng trung gian ghi xuống tầng Clean Parquet (Snappy, partitionBy ngày). F02–F04 đọc trực tiếp từ kho Clean để tận dụng Partition Pruning."],
        fill_color=CARD_BG, border_color=TEAL, title_color=TEAL, font_size=11.5,
    )
    _add_notes(s4, "Chỉ tay theo 5 vùng từ trái qua phải: Generator -> Raw/Kafka -> PySpark F01 tạo Clean/Quarantine Parquet -> F02-F04 đọc ngược từ Clean -> Serving -> Dashboard & Ground Truth.")

    # --------------------------------------------------------------------------
    # Slide 5: ERD & Bộ sinh dữ liệu 10 triệu sự kiện
    # --------------------------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    _add_chrome(s5, "4. Mô hình Dữ liệu (ERD) & Bộ sinh Đa quy mô S / M / L", "Đảm bảo quan hệ khóa ngoại, Skew 15%-1%, Sale spike x3 và Ground Truth cents", 5, total_slides, logo_path)
    s5.shapes.add_picture(str(fig_dir / "fig_2_2_erd_schema.png"), Inches(0.42), Inches(1.32), width=Inches(8.15))
    _add_card(
        s5, 8.72, 1.35, 4.18, 5.45,
        "Kỹ thuật Generator CLI",
        [
            "Đa quy mô tái lập 100% (--seed 42): S = 1M, M = 5M, L = 10M clicks (424.656 order_items) trong 90 ngày.",
            "Hiệu năng sinh: Vector hóa NumPy theo lô (--batch-size 250k) + bảng tra SEC_TO_HMS đạt ~122k ev/s không tràn RAM.",
            "Hành vi chuẩn: Chuỗi view -> cart -> purchase hợp lý; Skew 15% view vào 1% SP hot; 3 đợt Sale tăng x3 traffic.",
            "Lưu UTC & đối chứng độc lập: Cộng doanh thu bằng số nguyên cents vào ground_truth.json.",
        ],
        font_size=12.0,
    )
    _add_notes(s5, "Nhấn mạnh không copy nhân bản dòng để lên Mức L mà sinh theo batch bằng NumPy seed cố định; cộng tiền bằng số nguyên cents để Ground Truth không bị sai số float.")

    # --------------------------------------------------------------------------
    # Slide 6: Activity Diagram & F01
    # --------------------------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    _add_chrome(s6, "5. Luồng Hoạt động F01 – F05 & Định luật Bảo toàn F01", "Tổng đầu vào = Hợp lệ (Clean) + Lỗi (Quarantine) + Trùng lặp (Duplicate)", 6, total_slides, logo_path)
    s6.shapes.add_picture(str(fig_dir / "fig_3_1_activity_pipeline.png"), Inches(0.45), Inches(1.28), width=Inches(8.6))
    _add_card(
        s6, 9.2, 1.32, 3.68, 5.55,
        "Thiết kế F01 (PySpark)",
        [
            "Schema tường minh PERMISSIVE + cột _corrupt_record tránh quét 2 lần.",
            "Thứ tự vàng: Bắt lỗi Quarantine TRƯỚC -> Window(event_id).orderBy(ingest_ts) SAU.",
            "Broadcast Join bảng product (~10k dòng) để kiểm tra FK không gây shuffle bảng 10M.",
            "repartition('event_date') trước partitionBy() chống Small File Problem cho NameNode.",
        ],
        font_size=11.8,
    )
    _add_notes(s6, "Nếu thầy hỏi vì sao không dùng dropDuplicates() trước khi lọc lỗi Quarantine: vì nếu bản ghi đầu của 1 ID bị lỗi mà khử trùng trước sẽ làm mất hoặc sai tỷ lệ bảo toàn Clean + Q + Dup.")

    # --------------------------------------------------------------------------
    # Slide 7: Thuật toán F02, F03, F04
    # --------------------------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    _add_chrome(s7, "6. Thuật toán Phân tích Batch F02, F03 & F04", "Xử lý chính xác hành vi phiên, tiền tệ DECIMAL và sản phẩm kén mua", 7, total_slides, logo_path)
    _add_card(
        s7, 0.45, 1.4, 3.98, 5.4,
        "F02 – Session Funnel",
        [
            "Gom theo session_id trong 1 lần Shuffle duy nhất.",
            "Dùng Higher-Order Functions (filter, array_min) ép đúng thứ tự thời gian: t_view <= t_cart <= t_purchase.",
            "Loại bỏ phiên lỗi thứ tự (cart trước view) và KHÔNG đếm trùng purchase trong cùng 1 phiên.",
            "Mẫu số mỗi bước lấy đúng bước liền trước.",
        ],
        fill_color=CARD_BG, border_color=BLUE, font_size=12.3,
    )
    _add_card(
        s7, 4.68, 1.4, 3.98, 5.4,
        "F03 – Net Revenue",
        [
            "Nối session_id lấy channel từ click + Broadcast Join product lấy category.",
            "Chỉ cộng status == 'completed'; cancelled & refunded ghi nhận = 0.00.",
            "Dùng DECIMAL(18, 2) khử hoàn toàn sai số dấu phẩy động IEEE-754.",
            "Kết quả mức L ($48,224,271.67) khớp 100.00% Ground Truth tới từng cent!",
        ],
        fill_color=RGBColor(240, 253, 244), border_color=GREEN, title_color=GREEN, font_size=12.3,
    )
    _add_card(
        s7, 8.91, 1.4, 3.98, 5.4,
        "F04 – Xem nhiều Mua ít",
        [
            "Nhóm theo (product_id, session_id, channel, device) kiểm tra view & buy hợp lệ.",
            "Tổng hợp theo sản phẩm, lọc ngưỡng tối thiểu >= 100 view sessions.",
            "Xếp theo conversion_rate tăng dần & view_sessions giảm dần.",
            "Phân rã hiệu quả chuyển đổi theo Channel x Device phục vụ Marketing.",
        ],
        fill_color=RGBColor(255, 247, 237), border_color=ORANGE, title_color=ORANGE, font_size=12.3,
    )
    _add_notes(s7, "Nhấn mạnh 3 điểm ăn điểm: Higher-Order Function 1 shuffle ở F02, DECIMAL(18,2) ở F03 khớp Ground Truth 100% cả 3 mức S/M/L, và ngưỡng >=100 view sessions ở F04.")

    # --------------------------------------------------------------------------
    # Slide 8: F05 Structured Streaming
    # --------------------------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    _add_chrome(s8, "7. F05 – Spark Structured Streaming Near Real-Time", "Cửa sổ 5 phút theo event_time, Watermark 10 phút và Checkpoint Idempotent", 8, total_slides, logo_path)
    _add_card(
        s8, 0.45, 1.4, 6.0, 5.4,
        "Kiến trúc xử lý dữ liệu đến muộn & Chịu lỗi",
        [
            "Replay Producer: Sắp theo ingest_time, dùng kỹ thuật ghi nguyên tử staging -> os.replace() (File Stream) hoặc Kafka KRaft topic click_events.",
            "Window 5 phút trên event_ts: Phản ánh đúng thời điểm khách bấm chuột thay vì thời điểm server nhận (processing_time).",
            "withWatermark('event_ts', '10 minutes'): Giữ state trong 10p để đón trọn 2% late events (trễ 3–20p), đồng thời tự xóa state quá hạn tránh tràn RAM.",
            "dropDuplicates(['event_id', 'event_ts']): Giới hạn kích thước state khử trùng.",
        ],
        font_size=12.2,
    )
    _add_card(
        s8, 6.75, 1.4, 6.13, 5.4,
        "Đảm bảo Replay / Restart không nhân đôi số liệu",
        [
            "Lưu offset đã xử lý và trạng thái state tại option('checkpointLocation', ...).",
            "Cơ chế foreachBatch hợp nhất theo khóa duy nhất (window_start_utc, window_end_utc, channel).",
            "Khi tiến trình sập và khởi động lại từ checkpoint, ghi đè nguyên tử bảng Parquet f05_stream_clicks_5m → bảo toàn 100% số đếm (kiểm chứng bằng Unit Test F05).",
            "Hiển thị Dashboard theo window_start_vn (Asia/Ho_Chi_Minh UTC+7).",
        ],
        fill_color=RGBColor(245, 243, 255), border_color=RGBColor(109, 40, 217), title_color=RGBColor(109, 40, 217), font_size=12.2,
    )
    _add_notes(s8, "Thầy rất hay hỏi: Event-time khác gì Processing-time? Watermark 10 phút hoạt động theo công thức nào (max_event_time - 10p)? Nếu tắt giữa chừng bật lại có bị nhân đôi click không?")

    # --------------------------------------------------------------------------
    # Slide 9: Unit Test pytest 6/6
    # --------------------------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    _add_chrome(s9, "8. Kiểm thử Tự động Unit Test trên Bộ Dữ liệu Tính tay", "6/6 ca kiểm thử Pytest PASSED hoàn toàn trên bộ mẫu 20 clicks & 7 order_items", 9, total_slides, logo_path)
    s9.shapes.add_picture(str(fig_dir / "img_4_5_cli_pytest_running.png"), Inches(0.45), Inches(1.32), width=Inches(7.1))
    _add_card(
        s9, 7.75, 1.35, 5.15, 5.5,
        "6 kịch bản biên được kiểm chứng",
        [
            "F01 Clicks: 20 = 14 clean (có 1 late 180s) + 4 quarantine (4 lý do lỗi) + 2 duplicate.",
            "F01 Orders: 7 = 4 clean + 2 quarantine (qty=0, FK P999) + 1 dup.",
            "F02 Funnel: Loại S03 (cart trước view), chống đếm trùng purchase ở S01 -> kết quả khớp tay 5 → 3 → 2.",
            "F03 Revenue: Chỉ cộng completed ($160 + $15 = $175.00), cancelled/refunded = $0.00.",
            "F04 Threshold: Xếp hạng P02 (0.00) < P01 (0.25) ở ngưỡng 2; lọc sạch ở ngưỡng 100.",
            "F05 Streaming: Drop sự kiện trễ > 10p, khử trùng ES1, restart từ checkpoint giữ nguyên 3 clicks.",
        ],
        font_size=11.5,
    )
    _add_notes(s9, "Đây là ảnh chụp chạy thật pytest -v (6/6 passed) và verify_generated mức S khớp Ground Truth $4,941,708.77.")

    # --------------------------------------------------------------------------
    # Slide 10: Benchmark S/M/L
    # --------------------------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    _add_chrome(s10, "9. Benchmark Đa quy mô S / M / L (Trước vs Sau Tối ưu)", "Chạy lặp 3 lần lấy Median, tách riêng Spark Init và Processing (Mô phỏng 1 máy)", 10, total_slides, logo_path)
    b_rows = []
    for b in bench["batch_benchmarks"]:
        b_rows.append(
            [
                f"Mức {b['scale']} ({b['clicks_total']//1000000}M)",
                f"{b['storage']['raw_mb']:.1f} → {b['storage']['clean_parquet_mb']:.1f} MB",
                f"{b['baseline']['median_proc_sec']:.2f}s",
                f"{b['optimized']['median_proc_sec']:.2f}s",
                f"{b['optimized']['throughput_records_per_sec']:,.0f} ev/s",
                f"{b['speedup_x']}x",
                f"${b['net_revenue_completed']:,.2f}",
            ]
        )
    _add_table(
        s10, 0.45, 1.32, 12.43, 1.78,
        ["Quy mô", "Nén Raw → Parquet", "Trước Tối ưu", "Sau Tối ưu", "Opt Tốc độ", "Tăng tốc", "F03 (Khớp GT 100%)"],
        b_rows,
        [1.55, 2.35, 1.45, 1.45, 1.85, 1.2, 2.58],
        right_cols={1, 2, 3, 4, 5, 6},
        font_size=11.2,
    )
    s10.shapes.add_picture(str(fig_dir / "chart_4_1_batch_sml_runtime.png"), Inches(0.45), Inches(3.25), width=Inches(6.25))
    s10.shapes.add_picture(str(fig_dir / "chart_4_2_storage_compression.png"), Inches(6.85), Inches(3.25), width=Inches(6.0))
    _add_notes(s10, "Trên mức L 10 triệu clicks (2.17 GB Raw), nén Snappy Parquet giảm 4.86 lần dung lượng (còn 456.6 MB) và truy vấn tăng tốc 4.18 lần từ 13.03s xuống 3.12s nhờ Partition Pruning 30/90 ngày + Broadcast Join.")

    # --------------------------------------------------------------------------
    # Slide 11: Trường hợp tối ưu phản tác dụng
    # --------------------------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    _add_chrome(s11, "10. Phân tích Trường hợp Tối ưu Không Hiệu quả", "Bằng chứng thực nghiệm cảnh báo bẫy Over-Partitioning & Single-Use Cache", 11, total_slides, logo_path)
    s11.shapes.add_picture(str(fig_dir / "chart_4_3_ineffective_opt.png"), Inches(0.45), Inches(1.45), width=Inches(7.35))
    _add_card(
        s11, 8.0, 1.45, 4.88, 5.2,
        "Vì sao chậm hơn cả Baseline thô?",
        [
            "Thử nghiệm trên Mức S (1M clicks, lọc 30 ngày): Tối ưu chuẩn mất 2.29s; Baseline thô 4.37s; nhưng ép .repartition(256).cache() tăng vọt lên 7.02s (chậm hơn 3.07x so với tối ưu chuẩn!).",
            "Nguyên nhân 1 (Over-Shuffling): Ép chia 256 phân vùng trên tập dữ liệu chỉ ~15 MB nén gây Shuffle toàn bộ và tạo 256 task dư thừa.",
            "Nguyên nhân 2 (Single-Use Cache): Bảng đã .cache() chỉ dùng đúng 1 lần rồi unpersist, tốn thời gian serialize lưu RAM vô ích.",
            "Kết luận Tuning: Chỉ cache khi tái sử dụng >= 2 lần và giữ phân vùng khớp quy mô thực.",
        ],
        fill_color=RGBColor(255, 247, 237), border_color=ORANGE, title_color=ORANGE, font_size=12.0,
    )
    _add_notes(s11, "Đề bài yêu cầu phải báo cáo cả trường hợp tối ưu không hiệu quả. Slide này chứng minh nhóm hiểu bản chất cơ chế thực thi Spark chứ không lạm dụng cache() và repartition().")

    # --------------------------------------------------------------------------
    # Slide 12: Streaming Benchmark & Kết quả kinh doanh
    # --------------------------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    _add_chrome(s12, "11. Hiệu năng Streaming F05 (100 vs 300 ev/s) & Insight Kinh doanh", "Đo Throughput, p95 Latency, Backlog từ query.recentProgress & Biến động Sale", 12, total_slides, logo_path)
    s12.shapes.add_picture(str(fig_dir / "chart_4_6_stream_benchmark.png"), Inches(0.45), Inches(1.38), width=Inches(6.2))
    s12.shapes.add_picture(str(fig_dir / "chart_4_5_daily_revenue_salespike.png"), Inches(6.75), Inches(1.38), width=Inches(6.15))

    top_ch = f02_ch.iloc[0]
    bot_ch = f02_ch.iloc[-1]
    _add_card(
        s12, 0.45, 5.25, 12.43, 1.72,
        "Phát hiện chính từ thực nghiệm",
        [
            f"Streaming F05: Tăng tốc phát 100 → 300 ev/s giúp throughput tăng từ 32.7 → 121.5 ev/s (max backlog 3.708 dòng), p95 latency ổn định ~24–29s/micro-batch ghi Parquet trên Windows, dropped_by_watermark = 0.",
            f"Insight Kinh doanh (Mức S): Kênh {top_ch['channel']} chuyển đổi tốt nhất ({top_ch['overall_conversion_rate']*100:.2f}%), cao gấp {top_ch['overall_conversion_rate']/max(0.001, bot_ch['overall_conversion_rate']):.1f}x so với {bot_ch['channel']} ({bot_ch['overall_conversion_rate']*100:.2f}%); 3 đỉnh Sale đạt ~175k–190k USD/ngày.",
        ],
        fill_color=CARD_BG, border_color=BLUE, font_size=11.5,
    )
    _add_notes(s12, "Nhấn mạnh ở tốc độ 300 ev/s, mỗi batch gom được nhiều dòng hơn nên khấu hao chi phí ghi Parquet (~22s/batch), đẩy throughput lên gần 4 lần.")

    # --------------------------------------------------------------------------
    # Slide 13: Minh họa Dashboard Đang Chạy
    # --------------------------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    _add_chrome(s13, "12. Giao diện Streamlit Dashboard Đang Hoạt động (Mức S - 1M Clicks)", "Hiển thị giờ Asia/Ho_Chi_Minh (UTC+7), Bộ lọc Ngày & Kênh đồng bộ 5 Tab", 13, total_slides, logo_path)
    s13.shapes.add_picture(str(fig_dir / "img_4_1_dashboard_funnel.png"), Inches(0.45), Inches(1.35), width=Inches(6.15))
    s13.shapes.add_picture(str(fig_dir / "img_4_2_dashboard_revenue.png"), Inches(6.75), Inches(1.35), width=Inches(6.15))
    _add_card(
        s13, 0.45, 5.38, 12.43, 1.55,
        "Các tính năng trực quan đã triển khai đầy đủ",
        [
            "Tab 1: Phễu chuyển đổi tổng thể & từng Kênh | Tab 2: Doanh thu thuần 90 ngày (3 đỉnh Sale) & cơ cấu Ngành hàng | Tab 3: Top SP xem nhiều mua ít (>=100 views) | Tab 4: Click 5 phút Near Real-Time | Tab 5: Kiểm toán bảo toàn F01.",
        ],
        fill_color=LIGHT_BG, border_color=TEAL, title_color=TEAL, font_size=11.8,
    )
    _add_notes(s13, "Có thể chạy trực tiếp lệnh `streamlit run src/dashboard/app.py` để demo sống tương tác lọc Ngày/Kênh ngay trên lớp sau slide này.")

    # --------------------------------------------------------------------------
    # Slide 14: Kết luận & Hỏi đáp
    # --------------------------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    _add_chrome(s14, "13. Kết luận, Hạn chế & Hướng Phát triển", "Tổng kết kết quả Đồ án CS330 Đề tài 22 – Sẵn sàng Demo & Vấn đáp", 14, total_slides, logo_path)
    _add_card(
        s14, 0.45, 1.45, 6.05, 3.85,
        "Kết quả đạt được (100% đặc tả)",
        [
            "Hoàn thành trọn vẹn F01 – F05 trên PySpark 3.5.3, HDFS Parquet & Kafka/File Stream.",
            "Đối soát 100.00% doanh thu thuần & bảo toàn số dòng trên S (1M), M (5M), L (10M).",
            "Bộ 6/6 Unit Test Pytest PASSED & kịch bản Benchmark có đủ Trước/Sau/Phản tác dụng/Streaming.",
            "Đóng gói sạch chuẩn Docker Compose, Git, Báo cáo Word 11 bước & Sơ đồ Draw.io.",
        ],
        fill_color=RGBColor(240, 253, 244), border_color=GREEN, title_color=GREEN, font_size=12.5,
    )
    _add_card(
        s14, 6.8, 1.45, 6.08, 3.85,
        "Hạn chế & Hướng mở rộng",
        [
            "Hạn chế minh bạch: Thử nghiệm được chạy mô phỏng trên 1 máy vật lý (local[*]), không tuyên bố là cụm phân tán đa node chịu lỗi thật.",
            "Mở rộng 1: Triển khai cụm Spark + HDFS đa máy chủ (dfs.replication=3) và Delta Lake/Iceberg hỗ trợ ACID MERGE.",
            "Mở rộng 2: Kết nối mô hình MLlib dự đoán tỷ lệ rời bỏ giỏ hàng theo phiên.",
        ],
        fill_color=RGBColor(255, 247, 237), border_color=ORANGE, title_color=ORANGE, font_size=12.5,
    )
    end_banner = s14.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.45), Inches(5.55), Inches(12.43), Inches(1.25))
    end_banner.fill.solid()
    end_banner.fill.fore_color.rgb = NAVY
    end_banner.line.fill.background()
    etf = end_banner.text_frame
    etf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ep = etf.paragraphs[0]
    ep.alignment = PP_ALIGN.CENTER
    ep.text = "TRÂN TRỌNG CẢM ƠN THẦY / CÔ ĐÃ LẮNG NGHE! – MỜI ĐẶT CÂU HỎI & XEM LIVE DEMO"
    ep.font.name = FONT_NAME
    ep.font.size = Pt(18)
    ep.font.bold = True
    ep.font.color.rgb = WHITE

    _add_notes(s14, "Kết thúc bài thuyết trình, mời giảng viên đặt câu hỏi vấn đáp và sẵn sàng mở PowerShell / Streamlit demo trực tiếp.")

    out_pptx.parent.mkdir(parents=True, exist_ok=True)
    prs.save(str(out_pptx))
    print(f"[OK] Da xuat Slide Thuyet trinh ({len(prs.slides)} slides) tai: {out_pptx}")


if __name__ == "__main__":
    build_slides(PROJECT_ROOT / "reports" / "Slide_ThuyetTrinh_CS330_261IS33002_Nhom22_Project22.pptx")
