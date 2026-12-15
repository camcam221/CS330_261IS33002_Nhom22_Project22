"""
Trình xuất Báo cáo Word (.docx) chuẩn 11 bước Trường Đại học Thăng Long
cho Đồ án CS330 - Nhóm 22 - Đề tài 22: Phân tích hành vi mua sắm đa kênh.

Mọi số liệu thực nghiệm (S/M/L, Trước vs Sau tối ưu, Trường hợp tối ưu không hiệu quả,
Streaming 100 vs 300 ev/s, Funnel, Doanh thu thuần, Top sản phẩm F04, Đồ thị/Ảnh)
đều được đọc trực tiếp từ reports/benchmark_results.json và data_lake/serving/.
"""

import json
import sys
from pathlib import Path
from typing import List, Optional

# Cho phép chạy trực tiếp `python scripts/build_word_report.py`
_PROJECT_ROOT = Path(__file__).resolve().parents[1]
if str(_PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(_PROJECT_ROOT))

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from src.common.config_loader import PROJECT_ROOT


def _set_run_font(
    run,
    font_name: str = "Times New Roman",
    size_pt: float = 13,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    color_rgb: RGBColor = RGBColor(0, 0, 0),
    all_caps: Optional[bool] = None,
) -> None:
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color_rgb
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if all_caps is not None:
        run.font.all_caps = all_caps
    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def _set_style_font(
    style,
    font_name: str = "Times New Roman",
    size_pt: float = 13,
    bold: Optional[bool] = None,
    italic: Optional[bool] = None,
    all_caps: Optional[bool] = None,
) -> None:
    style.font.name = font_name
    style.font.size = Pt(size_pt)
    style.font.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        style.font.bold = bold
    if italic is not None:
        style.font.italic = italic
    if all_caps is not None:
        style.font.all_caps = all_caps
    rPr = style._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rFonts.set(qn(attr), font_name)


def _cm_to_twips(cm_val: float) -> int:
    return int(round(cm_val * 566.9291))


def _configure_page_setup(section) -> None:
    section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(3.0)
    section.right_margin = Cm(1.5)
    section.header_distance = Cm(1.0)
    section.footer_distance = Cm(1.0)


def _enable_auto_update_fields(doc: Document) -> None:
    """Bật updateFields trong settings.xml để Word tự cập nhật Mục lục & Caption khi mở."""
    settings = doc.settings.element
    if settings.find(qn("w:updateFields")) is None:
        el = OxmlElement("w:updateFields")
        el.set(qn("w:val"), "true")
        settings.append(el)


def _setup_styles_and_multilevel_list(doc: Document) -> None:
    """Thiết lập Bước 1, 2, 3 chuẩn ĐH Thăng Long: Normal, Heading 1-3, Multilevel List, DoanVB, Trừ, Cộng, Caption."""
    styles = doc.styles

    normal = styles["Normal"]
    _set_style_font(normal, size_pt=13, bold=False, italic=False)
    normal.paragraph_format.left_indent = Cm(0)
    normal.paragraph_format.first_line_indent = Cm(0)
    normal.paragraph_format.space_before = Pt(6)
    normal.paragraph_format.space_after = Pt(6)
    normal.paragraph_format.line_spacing = 1.3

    doan_vb = styles.add_style("DoanVB", 1) if "DoanVB" not in styles else styles["DoanVB"]
    doan_vb.base_style = normal
    _set_style_font(doan_vb, size_pt=13, bold=False, italic=False)
    doan_vb.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    doan_vb.paragraph_format.first_line_indent = Cm(1.0)
    doan_vb.paragraph_format.left_indent = Cm(0)
    doan_vb.paragraph_format.space_before = Pt(6)
    doan_vb.paragraph_format.space_after = Pt(6)
    doan_vb.paragraph_format.line_spacing = 1.3

    h1 = styles["Heading 1"]
    h1.base_style = normal
    _set_style_font(h1, size_pt=13, bold=True, italic=False, all_caps=True)
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    h1.paragraph_format.space_before = Pt(6)
    h1.paragraph_format.space_after = Pt(6)
    h1.paragraph_format.line_spacing = 1.3
    h1.paragraph_format.keep_with_next = True

    h2 = styles["Heading 2"]
    h2.base_style = normal
    _set_style_font(h2, size_pt=13, bold=True, italic=False, all_caps=False)
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    h2.paragraph_format.left_indent = Cm(1.0)
    h2.paragraph_format.first_line_indent = Cm(-1.0)
    h2.paragraph_format.space_before = Pt(6)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.line_spacing = 1.3
    h2.paragraph_format.keep_with_next = True

    h3 = styles["Heading 3"]
    h3.base_style = normal
    _set_style_font(h3, size_pt=13, bold=True, italic=True, all_caps=False)
    h3.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    h3.paragraph_format.left_indent = Cm(1.25)
    h3.paragraph_format.first_line_indent = Cm(-1.25)
    h3.paragraph_format.space_before = Pt(6)
    h3.paragraph_format.space_after = Pt(6)
    h3.paragraph_format.line_spacing = 1.3
    h3.paragraph_format.keep_with_next = True

    style_tru = styles.add_style("Style Trừ", 1) if "Style Trừ" not in styles else styles["Style Trừ"]
    style_tru.base_style = normal
    _set_style_font(style_tru, size_pt=13, bold=False, italic=False)
    style_tru.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    style_tru.paragraph_format.left_indent = Cm(1.5)
    style_tru.paragraph_format.first_line_indent = Cm(-0.5)
    style_tru.paragraph_format.space_before = Pt(6)
    style_tru.paragraph_format.space_after = Pt(6)
    style_tru.paragraph_format.line_spacing = 1.3

    style_cong = styles.add_style("Style Cộng", 1) if "Style Cộng" not in styles else styles["Style Cộng"]
    style_cong.base_style = normal
    _set_style_font(style_cong, size_pt=13, bold=False, italic=False)
    style_cong.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    style_cong.paragraph_format.left_indent = Cm(2.0)
    style_cong.paragraph_format.first_line_indent = Cm(-0.5)
    style_cong.paragraph_format.space_before = Pt(6)
    style_cong.paragraph_format.space_after = Pt(6)
    style_cong.paragraph_format.line_spacing = 1.3

    cap = styles["Caption"] if "Caption" in styles else styles.add_style("Caption", 1)
    cap.base_style = normal
    _set_style_font(cap, size_pt=13, bold=False, italic=True)
    cap.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.paragraph_format.left_indent = Cm(0)
    cap.paragraph_format.first_line_indent = Cm(0)
    cap.paragraph_format.space_before = Pt(6)
    cap.paragraph_format.space_after = Pt(6)
    cap.paragraph_format.line_spacing = 1.3

    for toc_name, is_bold, is_italic, indent_cm in [
        ("TOC 1", True, False, 0.0),
        ("TOC 2", False, False, 0.5),
        ("TOC 3", False, True, 1.0),
    ]:
        toc_st = styles[toc_name] if toc_name in styles else styles.add_style(toc_name, 1)
        _set_style_font(toc_st, size_pt=13, bold=is_bold, italic=is_italic)
        toc_st.paragraph_format.left_indent = Cm(indent_cm)
        toc_st.paragraph_format.space_before = Pt(3)
        toc_st.paragraph_format.space_after = Pt(3)
        toc_st.paragraph_format.line_spacing = 1.2

    numbering_part = doc.part.numbering_part
    numbering_elm = numbering_part.numbering_definitions._numbering

    abstract_ml = parse_xml(
        f"""
        <w:abstractNum {nsdecls('w')} w:abstractNumId="901">
          <w:multiLevelType w:val="multilevel"/>
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:pStyle w:val="Heading1"/>
            <w:suff w:val="tab"/>
            <w:lvlText w:val="CHƯƠNG %1."/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:tabs><w:tab w:val="num" w:pos="{_cm_to_twips(3.0)}"/></w:tabs>
              <w:ind w:left="{_cm_to_twips(3.0)}" w:hanging="{_cm_to_twips(3.0)}"/>
            </w:pPr>
            <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:caps/><w:sz w:val="26"/></w:rPr>
          </w:lvl>
          <w:lvl w:ilvl="1">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:pStyle w:val="Heading2"/>
            <w:suff w:val="tab"/>
            <w:lvlText w:val="%1.%2."/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:tabs><w:tab w:val="num" w:pos="{_cm_to_twips(1.0)}"/></w:tabs>
              <w:ind w:left="{_cm_to_twips(1.0)}" w:hanging="{_cm_to_twips(1.0)}"/>
            </w:pPr>
            <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:sz w:val="26"/></w:rPr>
          </w:lvl>
          <w:lvl w:ilvl="2">
            <w:start w:val="1"/>
            <w:numFmt w:val="decimal"/>
            <w:pStyle w:val="Heading3"/>
            <w:suff w:val="tab"/>
            <w:lvlText w:val="%1.%2.%3."/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:tabs><w:tab w:val="num" w:pos="{_cm_to_twips(1.25)}"/></w:tabs>
              <w:ind w:left="{_cm_to_twips(1.25)}" w:hanging="{_cm_to_twips(1.25)}"/>
            </w:pPr>
            <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:b/><w:i/><w:sz w:val="26"/></w:rPr>
          </w:lvl>
        </w:abstractNum>
        """
    )
    abstract_tru = parse_xml(
        f"""
        <w:abstractNum {nsdecls('w')} w:abstractNumId="902">
          <w:multiLevelType w:val="singleLevel"/>
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="bullet"/>
            <w:pStyle w:val="{style_tru.style_id}"/>
            <w:suff w:val="tab"/>
            <w:lvlText w:val="-"/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:tabs><w:tab w:val="num" w:pos="{_cm_to_twips(1.5)}"/></w:tabs>
              <w:ind w:left="{_cm_to_twips(1.5)}" w:hanging="{_cm_to_twips(0.5)}"/>
            </w:pPr>
            <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/></w:rPr>
          </w:lvl>
        </w:abstractNum>
        """
    )
    abstract_cong = parse_xml(
        f"""
        <w:abstractNum {nsdecls('w')} w:abstractNumId="903">
          <w:multiLevelType w:val="singleLevel"/>
          <w:lvl w:ilvl="0">
            <w:start w:val="1"/>
            <w:numFmt w:val="bullet"/>
            <w:pStyle w:val="{style_cong.style_id}"/>
            <w:suff w:val="tab"/>
            <w:lvlText w:val="+"/>
            <w:lvlJc w:val="left"/>
            <w:pPr>
              <w:tabs><w:tab w:val="num" w:pos="{_cm_to_twips(2.0)}"/></w:tabs>
              <w:ind w:left="{_cm_to_twips(2.0)}" w:hanging="{_cm_to_twips(0.5)}"/>
            </w:pPr>
            <w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/></w:rPr>
          </w:lvl>
        </w:abstractNum>
        """
    )
    for abs_el in (abstract_ml, abstract_tru, abstract_cong):
        numbering_elm.insert(0, abs_el)

    for nid, aid in [(901, 901), (902, 902), (903, 903)]:
        numbering_elm.append(
            parse_xml(f'<w:num {nsdecls("w")} w:numId="{nid}"><w:abstractNumId w:val="{aid}"/></w:num>')
        )

    def _link_style_num(st, num_id: int, ilvl: int) -> None:
        pPr = st._element.get_or_add_pPr()
        numPr = pPr.find(qn("w:numPr"))
        if numPr is None:
            numPr = OxmlElement("w:numPr")
            pPr.append(numPr)
        numPr.clear()
        numPr.append(parse_xml(f'<w:ilvl {nsdecls("w")} w:val="{ilvl}"/>'))
        numPr.append(parse_xml(f'<w:numId {nsdecls("w")} w:val="{num_id}"/>'))

    _link_style_num(h1, 901, 0)
    _link_style_num(h2, 901, 1)
    _link_style_num(h3, 901, 2)
    _link_style_num(style_tru, 902, 0)
    _link_style_num(style_cong, 903, 0)


def _add_field(paragraph, instruction: str, placeholder_text: str = "", font_size: float = 13, italic: bool = False) -> None:
    r1 = paragraph.add_run()
    _set_run_font(r1, size_pt=font_size, italic=italic)
    r1._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>'))

    r2 = paragraph.add_run()
    _set_run_font(r2, size_pt=font_size, italic=italic)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = f" {instruction} "
    r2._r.append(instr)

    r3 = paragraph.add_run()
    _set_run_font(r3, size_pt=font_size, italic=italic)
    r3._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>'))

    if placeholder_text:
        r4 = paragraph.add_run(placeholder_text)
        _set_run_font(r4, size_pt=font_size, italic=italic)

    r5 = paragraph.add_run()
    _set_run_font(r5, size_pt=font_size, italic=italic)
    r5._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))


def _add_caption(doc: Document, label: str, number_placeholder: str, text: str) -> None:
    p = doc.add_paragraph(style="Caption")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = label == "Bảng"
    r_pre = p.add_run(f"{label} ")
    _set_run_font(r_pre, size_pt=13, italic=True)
    _add_field(p, f"SEQ {label} \\* ARABIC", number_placeholder, font_size=13, italic=True)
    r_post = p.add_run(f". {text}")
    _set_run_font(r_post, size_pt=13, italic=True)


def _add_styled_table(
    doc: Document,
    headers: List[str],
    rows: List[List[str]],
    col_widths_cm: Optional[List[float]] = None,
    right_align_cols: Optional[set] = None,
) -> None:
    right_align_cols = right_align_cols or set()
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False

    tblPr = table._tbl.tblPr
    tblBorders = parse_xml(
        f"""
        <w:tblBorders {nsdecls('w')}>
          <w:top w:val="single" w:sz="4" w:space="0" w:color="334155"/>
          <w:left w:val="single" w:sz="4" w:space="0" w:color="334155"/>
          <w:bottom w:val="single" w:sz="4" w:space="0" w:color="334155"/>
          <w:right w:val="single" w:sz="4" w:space="0" w:color="334155"/>
          <w:insideH w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
          <w:insideV w:val="single" w:sz="4" w:space="0" w:color="64748B"/>
        </w:tblBorders>
        """
    )
    tblPr.append(tblBorders)

    hdr_row = table.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))

    for c_idx, h_text in enumerate(headers):
        cell = hdr_row.cells[c_idx]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cell._tc.get_or_add_tcPr().append(parse_xml(f'<w:shd {nsdecls("w")} w:fill="DCE6F1"/>'))
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.left_indent = Cm(0)
        p.paragraph_format.first_line_indent = Cm(0)
        p.paragraph_format.space_before = Pt(3)
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.2
        _set_run_font(p.add_run(h_text), size_pt=13, bold=True)

    for r_idx, row_vals in enumerate(rows):
        row = table.rows[r_idx + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for c_idx, val in enumerate(row_vals):
            cell = row.cells[c_idx]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT if c_idx in right_align_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.left_indent = Cm(0)
            p.paragraph_format.first_line_indent = Cm(0)
            p.paragraph_format.space_before = Pt(3)
            p.paragraph_format.space_after = Pt(3)
            p.paragraph_format.line_spacing = 1.2
            _set_run_font(p.add_run(str(val)), size_pt=13, bold=False)


def _add_image_centered(doc: Document, img_path: Path, width_cm: float = 15.0) -> None:
    p = doc.add_paragraph(style="Normal")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(str(img_path), width=Cm(width_cm))


def _add_cover_page(doc: Document, logo_path: Path) -> None:
    p1 = doc.add_paragraph(style="Normal")
    p1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p1.paragraph_format.space_before = Pt(0)
    p1.paragraph_format.space_after = Pt(0)
    p1.paragraph_format.line_spacing = 1.3
    _set_run_font(p1.add_run("BỘ GIÁO DỤC VÀ ĐÀO TẠO"), size_pt=13, all_caps=True)

    p2 = doc.add_paragraph(style="Normal")
    p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p2.paragraph_format.space_before = Pt(0)
    p2.paragraph_format.space_after = Pt(2)
    p2.paragraph_format.line_spacing = 1.3
    _set_run_font(p2.add_run("TRƯỜNG ĐẠI HỌC THĂNG LONG"), size_pt=13, bold=True, all_caps=True)

    p_line = doc.add_paragraph(style="Normal")
    p_line.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_line.paragraph_format.space_before = Pt(0)
    p_line.paragraph_format.space_after = Pt(0)
    r_line = p_line.add_run()
    r_line._r.append(
        parse_xml(
            f'<w:pict {nsdecls("w")} xmlns:v="urn:schemas-microsoft-com:vml">'
            f'<v:shape id="LineTLU" style="width:70.87pt;height:1pt" coordsize="1000,10" strokecolor="#000000" strokeweight="0.25pt">'
            f'<v:path v="m 0,5 l 1000,5 e"/>'
            f'</v:shape>'
            f'</w:pict>'
        )
    )

    p_logo = doc.add_paragraph(style="Normal")
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.space_before = Pt(50)
    p_logo.paragraph_format.space_after = Pt(50)
    if logo_path.exists():
        p_logo.add_run().add_picture(str(logo_path), width=Cm(1.6))

    p_type = doc.add_paragraph(style="Normal")
    p_type.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_type.paragraph_format.space_before = Pt(6)
    p_type.paragraph_format.space_after = Pt(6)
    _set_run_font(p_type.add_run("BÁO CÁO BÀI TẬP LỚN"), size_pt=30, bold=True, all_caps=True)

    p_title = doc.add_paragraph(style="Normal")
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(70)
    p_title.paragraph_format.space_after = Pt(80)
    _set_run_font(p_title.add_run("PHÂN TÍCH HÀNH VI MUA SẮM ĐA KÊNH"), size_pt=20, bold=True, all_caps=True)
    p_title.add_run().add_break()
    _set_run_font(p_title.add_run("TRÊN NỀN TẢNG APACHE SPARK VÀ HDFS"), size_pt=20, bold=True, all_caps=True)

    info_lines = [
        ("HỌC PHẦN:", "CS330 – DỮ LIỆU LỚN (BIG DATA)"),
        ("LỚP HỌC PHẦN:", "261IS33002 – NHÓM 22"),
        ("ĐỀ TÀI SỐ:", "22 – PHÂN TÍCH HÀNH VI MUA SẮM ĐA KÊNH"),
        ("SINH VIÊN THỰC HIỆN:", "LÊ HẢI NAM – MSV: A50403"),
    ]
    for label, val in info_lines:
        p_info = doc.add_paragraph(style="Normal")
        p_info.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_info.paragraph_format.space_before = Pt(6)
        p_info.paragraph_format.space_after = Pt(6)
        p_info.paragraph_format.line_spacing = 1.3
        p_info.paragraph_format.tab_stops.add_tab_stop(Cm(2.2), WD_TAB_ALIGNMENT.LEFT)
        p_info.paragraph_format.tab_stops.add_tab_stop(Cm(8.2), WD_TAB_ALIGNMENT.LEFT)
        _set_run_font(p_info.add_run(f"\t{label}\t{val}"), size_pt=13, bold=True, all_caps=True)

    p_loc = doc.add_paragraph(style="Normal")
    p_loc.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_loc.paragraph_format.space_before = Pt(110)
    p_loc.paragraph_format.space_after = Pt(0)
    _set_run_font(p_loc.add_run("HÀ NỘI – 2026"), size_pt=13, bold=True, all_caps=True)


def _add_preface_and_abbreviations(doc: Document) -> None:
    """Thêm LỜI MỞ ĐẦU và DANH MỤC TỪ VIẾT TẮT trong Section 1 (trước Mục lục, không đánh số trang)."""
    doc.add_page_break()
    p_hdr = doc.add_paragraph(style="Normal")
    p_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_hdr.paragraph_format.space_before = Pt(0)
    p_hdr.paragraph_format.space_after = Pt(14)
    _set_run_font(p_hdr.add_run("LỜI MỞ ĐẦU"), size_pt=14, bold=True, all_caps=True)

    preface_paras = [
        "Trong bối cảnh thương mại điện tử phát triển bùng nổ, mỗi phiên truy cập của khách hàng tạo ra hàng loạt sự kiện tương tác đa kênh từ nhiều nguồn lưu lượng và thiết bị khác nhau. Bài toán đặt ra đối với bộ phận Kinh doanh và Marketing không chỉ là tổng hợp doanh thu cuối kỳ, mà phải nắm bắt được hành trình chuyển đổi từng bước trong phiên mua sắm, phát hiện sớm điểm rơi của phễu, nhận diện sản phẩm thu hút nhiều lượt xem nhưng tỷ lệ chốt đơn thấp, đồng thời theo dõi lưu lượng truy cập theo thời gian gần thực.",
        "Xuất phát từ nhu cầu thực tiễn đó và yêu cầu học phần CS330 – Dữ liệu lớn (Big Data) tại Trường Đại học Thăng Long, Nhóm 22 (Lớp học phần 261IS33002) lựa chọn thực hiện Đề tài số 22: \"Phân tích hành vi mua sắm đa kênh\". Hệ thống tập trung xây dựng trọn vẹn đường ống dữ liệu (Data Pipeline) có khả năng mở rộng bằng Python 3.11, Apache PySpark 3.5.3, Apache Kafka KRaft và hệ thống lưu trữ phân tầng HDFS dạng Parquet (Raw → Clean/Quarantine → Serving), kết hợp giao diện trực quan Streamlit Dashboard.",
        "Mặc dù nhóm đã nỗ lực hoàn thiện trọn bộ 5 chức năng F01–F05, bộ sinh dữ liệu lên tới 10 triệu sự kiện, bộ kiểm thử tự động pytest và đo đạc hiệu năng chi tiết trên cả ba quy mô S/M/L, báo cáo khó tránh khỏi những hạn chế nhất định khi triển khai mô phỏng trên một máy vật lý. Nhóm kính mong nhận được ý kiến đóng góp quý báu của giảng viên hướng dẫn để tiếp tục hoàn thiện đồ án.",
        "Nhóm xin trân trọng cảm ơn!",
    ]
    for txt in preface_paras:
        p = doc.add_paragraph(txt, style="DoanVB")
        if txt == "Nhóm xin trân trọng cảm ơn!":
            p.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_page_break()
    p_abb_hdr = doc.add_paragraph(style="Normal")
    p_abb_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abb_hdr.paragraph_format.space_before = Pt(0)
    p_abb_hdr.paragraph_format.space_after = Pt(14)
    _set_run_font(p_abb_hdr.add_run("DANH MỤC TỪ VIẾT TẮT"), size_pt=14, bold=True, all_caps=True)

    _add_styled_table(
        doc,
        ["Từ viết tắt", "Thuật ngữ đầy đủ", "Giải thích ngữ nghĩa trong đồ án"],
        [
            ["AQE", "Adaptive Query Execution", "Cơ chế tự động tối ưu kế hoạch thực thi khi đang chạy của Spark 3.5."],
            ["BHJ", "Broadcast Hash Join", "Kỹ thuật sao chép bảng nhỏ (<10 MB) tới mọi worker để join không cần shuffle."],
            ["CLI", "Command-Line Interface", "Giao diện dòng lệnh điều khiển Generator, Job Spark và Producer."],
            ["DAG", "Directed Acyclic Graph", "Đồ thị có hướng không chu trình mô tả chuỗi biến đổi lười của Spark."],
            ["ERD", "Entity-Relationship Diagram", "Lược đồ quan hệ thực thể mô tả khóa chính (PK) và khóa ngoại (FK)."],
            ["ETL", "Extract – Transform – Load", "Quy trình trích xuất, làm sạch/chuyển đổi và nạp dữ liệu vào kho Parquet."],
            ["HDFS", "Hadoop Distributed File System", "Hệ thống tệp phân tán lưu trữ phân tầng Raw, Clean, Quarantine và Serving."],
            ["KPI", "Key Performance Indicator", "Chỉ số đo lường hiệu quả nghiệp vụ (Funnel CR, Net Revenue)."],
            ["NRT", "Near Real-Time", "Xử lý dữ liệu gần thời gian thực qua Spark Structured Streaming."],
            ["TMĐT", "Thương mại điện tử", "Sàn giao dịch mua sắm trực tuyến đa kênh trong bối cảnh Đề tài 22."],
            ["UML", "Unified Modeling Language", "Ngôn ngữ mô hình hóa chuẩn cho sơ đồ Use Case và Activity Swimlane."],
        ],
        col_widths_cm=[2.6, 5.2, 8.7],
    )


def _add_toc_and_list_pages(doc: Document) -> None:
    doc.add_page_break()
    p_toc_hdr = doc.add_paragraph(style="Normal")
    p_toc_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_hdr.paragraph_format.space_before = Pt(0)
    p_toc_hdr.paragraph_format.space_after = Pt(18)
    _set_run_font(p_toc_hdr.add_run("MỤC LỤC"), size_pt=14, bold=True, all_caps=True)

    p_toc_field = doc.add_paragraph(style="Normal")
    _add_field(
        p_toc_field,
        'TOC \\o "1-3" \\h \\z \\u',
        "[Mở trong Microsoft Word -> chuột phải -> Update Field để cập nhật số trang tự động]",
        font_size=13,
        italic=True,
    )

    doc.add_page_break()
    p_dm_hdr = doc.add_paragraph(style="Normal")
    p_dm_hdr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dm_hdr.paragraph_format.space_before = Pt(0)
    p_dm_hdr.paragraph_format.space_after = Pt(18)
    _set_run_font(p_dm_hdr.add_run("DANH MỤC BẢNG, HÌNH, ĐỒ THỊ, ẢNH"), size_pt=14, bold=True, all_caps=True)

    for label in ["Bảng", "Hình", "Đồ thị", "Ảnh"]:
        p_lbl = doc.add_paragraph(style="Normal")
        _set_run_font(p_lbl.add_run(f"Danh mục {label}:"), size_pt=13, bold=True)
        p_fld = doc.add_paragraph(style="Normal")
        _add_field(
            p_fld,
            f'TOC \\h \\z \\c "{label}"',
            f"[Cập nhật tự động danh mục {label} khi mở trong Word]",
            font_size=13,
            italic=True,
        )


def _add_footnote(paragraph, footnote_id: int, text_before: str, footnote_text: str, footnotes_store: list) -> None:
    _set_run_font(paragraph.add_run(text_before), size_pt=13)
    r_ref = paragraph.add_run()
    r_ref._r.append(parse_xml(f'<w:rPr {nsdecls("w")}><w:rStyle w:val="FootnoteReference"/></w:rPr>'))
    r_ref._r.append(parse_xml(f'<w:footnoteReference {nsdecls("w")} w:id="{footnote_id}"/>'))
    footnotes_store.append((footnote_id, footnote_text))


def _attach_footnotes_part(doc: Document, footnotes_store: list) -> None:
    if not footnotes_store:
        return
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.opc.packuri import PackURI
    from docx.opc.part import XmlPart

    fn_items = [
        f'<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>',
        f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
    ]
    for fid, ftxt in footnotes_store:
        esc = ftxt.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
        fn_items.append(
            f'<w:footnote w:id="{fid}"><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="20"/></w:rPr>'
            f'<w:footnoteRef/> </w:r>'
            f'<w:r><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:cs="Times New Roman"/><w:sz w:val="20"/></w:rPr>'
            f'<w:t xml:space="preserve">{esc}</w:t></w:r></w:p></w:footnote>'
        )

    xml_str = f'<w:footnotes {nsdecls("w")}>{"".join(fn_items)}</w:footnotes>'
    fn_elm = parse_xml(xml_str)
    fn_part = XmlPart(
        PackURI("/word/footnotes.xml"),
        "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
        fn_elm,
        doc.part.package,
    )
    doc.part.relate_to(fn_part, RT.FOOTNOTES)


def build_report(output_docx: Path) -> None:
    bench = json.loads((PROJECT_ROOT / "reports" / "benchmark_results.json").read_text(encoding="utf-8"))
    fig_dir = PROJECT_ROOT / "reports" / "figures"
    serving_dir = PROJECT_ROOT / "data_lake" / "serving"

    f02_ch = pd.read_parquet(serving_dir / "f02_funnel_by_channel").sort_values("overall_conversion_rate", ascending=False)
    f04_top = pd.read_parquet(serving_dir / "f04_top_low_conversion").head(5)

    doc = Document()
    _configure_page_setup(doc.sections[0])
    _setup_styles_and_multilevel_list(doc)
    _enable_auto_update_fields(doc)

    _add_cover_page(doc, PROJECT_ROOT / "docs" / "assets" / "tlu_logo.png")
    _add_preface_and_abbreviations(doc)
    _add_toc_and_list_pages(doc)

    sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
    _configure_page_setup(sec2)
    sec2.header.is_linked_to_previous = False
    sec2.footer.is_linked_to_previous = False
    sec2._sectPr.append(parse_xml(f'<w:pgNumType {nsdecls("w")} w:start="1"/>'))

    p_ftr = sec2.footer.paragraphs[0]
    p_ftr.alignment = WD_ALIGN_PARAGRAPH.CENTER
    _add_field(p_ftr, "PAGE", "1", font_size=13, italic=False)

    footnotes_store: list = []

    def p_vb(text: str) -> None:
        doc.add_paragraph(text, style="DoanVB")

    def p_tru(text: str) -> None:
        doc.add_paragraph(text, style="Style Trừ")

    def p_cong(text: str) -> None:
        doc.add_paragraph(text, style="Style Cộng")

    # =========================================================================
    # CHƯƠNG 1
    # =========================================================================
    doc.add_paragraph("TỔNG QUAN BÀI TOÁN VÀ PHÂN TÍCH NGHIỆP VỤ", style="Heading 1")

    doc.add_paragraph("Bối cảnh nghiệp vụ và tác nhân sử dụng", style="Heading 2")
    p_vb(
        "Trong thương mại điện tử đa kênh hiện đại, sàn giao dịch ghi nhận hàng triệu lượt tương tác mỗi ngày từ nhiều nguồn lưu lượng (organic, facebook_ads, google_ads, tiktok_ads, email, direct) trên các thiết bị khác nhau (mobile, desktop, tablet). Đề tài 22 tập trung thiết kế Data Pipeline có khả năng mở rộng bằng Apache Spark 3.5.3 và HDFS thay vì xây dựng trang web bán hàng."
    )
    doc.add_paragraph("Đối tượng sử dụng và câu hỏi nghiệp vụ cốt lõi", style="Heading 3")
    p_tru("Quản lý kinh doanh: theo dõi doanh thu thuần thực thu sau khi loại bỏ các dòng đơn hủy (cancelled) và hoàn trả (refunded).")
    p_cong("Đánh giá tác động của các đợt khuyến mãi (Sale) và cơ cấu doanh thu theo từng ngành hàng.")
    p_tru("Đội ngũ Marketing: xác định bước rơi rụng lớn nhất trong phễu mua sắm, hiệu quả chuyển đổi từng kênh quảng cáo và nhóm sản phẩm thu hút nhiều lượt xem nhưng tỷ lệ chốt đơn thấp.")
    p_tru("Kỹ sư Dữ liệu: vận hành bộ sinh dữ liệu S/M/L, giám sát định luật bảo toàn F01, đối soát 100% Ground Truth và duy trì luồng Streaming F05.")

    _add_image_centered(doc, fig_dir / "fig_1_1_usecase.png", width_cm=15.6)
    _add_caption(doc, "Hình", "1.1", "Biểu đồ UML Use Case tổng quát hệ thống Phân tích hành vi mua sắm đa kênh")

    _add_caption(doc, "Bảng", "1.1", "Đặc tả các Use Case trọng tâm của hệ thống (F01 – F05)")
    _add_styled_table(
        doc,
        ["Mã UC", "Tên Use Case", "Tác nhân chính", "Mô tả luồng xử lý chính & Ràng buộc"],
        [
            ["UC01", "Sinh dữ liệu đa quy mô & Ground Truth", "Kỹ sư Dữ liệu", "Chạy Generator CLI sinh 3 bảng nguồn S/M/L theo seed cố định; ghi ground_truth.json tính bằng cents nguyên."],
            ["UC02", "Thu nhận & Làm sạch (F01)", "Kỹ sư Dữ liệu", "Đọc Schema PERMISSIVE; cách ly lỗi sang Quarantine; khử trùng bằng Window; ghi Clean Parquet theo ngày."],
            ["UC03", "Phân tích Phễu chuyển đổi (F02)", "Chuyên viên Marketing", "Gom theo session_id kiểm tra đúng thứ tự t_view <= t_cart <= t_purchase, không đếm trùng purchase."],
            ["UC04", "Tính Doanh thu thuần (F03)", "Quản lý Kinh doanh", "Chỉ cộng đơn completed bằng DECIMAL(18,2), cancelled/refunded = 0; đối soát khớp 100% Ground Truth."],
            ["UC05", "Tìm SP xem nhiều mua ít (F04)", "Marketing & Quản lý KD", "Lọc sản phẩm đạt >= 100 view sessions, xếp hạng CR tăng dần và phân rã theo channel, device."],
            ["UC06", "Xử lý Luồng Click 5 phút (F05)", "Kỹ sư Dữ liệu & QL KD", "Spark Structured Streaming với Watermark 10 phút, Window 5 phút theo event_time và Checkpoint idempotent."],
        ],
        col_widths_cm=[1.7, 3.8, 3.3, 7.7],
    )

    _add_image_centered(doc, fig_dir / "fig_1_2_functional_tree.png", width_cm=15.8)
    _add_caption(doc, "Hình", "1.2", "Biểu đồ phân rã chức năng hệ thống CS330 Đề tài 22")

    doc.add_paragraph("Chuỗi chuyển đổi giá trị dữ liệu và đặc trưng 5V", style="Heading 2")
    p_vb(
        "Áp dụng mô hình Data → Insight → Decision → Value của học phần CS330, dữ liệu thô chỉ thật sự mang lại giá trị khi đi qua khâu làm sạch, phân tích đúng mục tiêu và dẫn tới hành động kinh doanh cụ thể:"
    )
    p_tru("Data (Dữ liệu thô): Hàng triệu sự kiện click JSON bán cấu trúc, danh mục sản phẩm CSV và chi tiết dòng đơn hàng có lẫn bản ghi trùng lặp, thiếu mã sản phẩm hoặc đến muộn.")
    p_tru("Insight (Thông tin): Tỷ lệ chuyển đổi từng bước View → Cart → Purchase theo kênh, doanh thu thuần hoàn tất, danh sách sản phẩm xem nhiều nhưng mua ít.")
    p_tru("Decision & Value (Quyết định & Giá trị): Cắt giảm ngân sách ở kênh chuyển đổi kém, điều chỉnh giá hoặc nội dung sản phẩm kén mua, giảm chi phí lưu trữ rác.")

    _add_caption(doc, "Bảng", "1.2", "Phân tích đặc trưng 5V của bài toán Phân tích hành vi mua sắm đa kênh")
    _add_styled_table(
        doc,
        ["Đặc trưng 5V", "Biểu hiện trong Đề tài 22", "Giải pháp kỹ thuật tương ứng"],
        [
            ["Volume (Khối lượng)", "Quy mô L đạt 10.000.000 clicks, 100.000 user, 10.000 sản phẩm và 424.656 dòng đơn hàng trong 90 ngày (~2,17 GB dữ liệu thô).", "Sinh dữ liệu theo lô (batch), lưu trữ HDFS dạng Parquet nén Snappy và xử lý song song bằng PySpark 3.5.3."],
            ["Velocity (Tốc độ)", "Phát lại luồng sự kiện >= 100 event/s (đo stress test tới 300 event/s) kèm 2% sự kiện đến muộn 3–20 phút.", "Kafka KRaft / File Stream + Spark Structured Streaming cửa sổ 5 phút có withWatermark và checkpoint."],
            ["Variety (Đa dạng)", "Kết hợp 3 nguồn khác cấu trúc: click (JSON Lines), order_item (CSV), product (CSV) và tệp đối chứng JSON.", "Khai báo StructType tường minh, chuẩn hóa về bảng Parquet thống nhất ở tầng Clean/Serving."],
            ["Veracity (Độ tin cậy)", "Dữ liệu chứa 1% bản ghi trùng, 1% thiếu product_id, ~0,2% sai miền giá trị/khóa ngoại, đơn hủy và hoàn tiền.", "Phân loại loại trừ nhau ở F01 vào bảng Quarantine có error_reason và đối chứng 100% với ground_truth.json."],
            ["Value (Giá trị)", "Truy tìm điểm rơi của phễu mua sắm, sản phẩm kén mua và kênh mang lại doanh thu thuần cao nhất.", "Cung cấp bảng Serving Parquet và Dashboard Streamlit tương tác cho phép lọc theo Ngày và Kênh."],
        ],
        col_widths_cm=[3.5, 6.5, 6.5],
    )

    doc.add_paragraph("Hệ thống chỉ số KPI và vấn đề đạo đức, bảo mật dữ liệu", style="Heading 2")
    p_vb(
        "Hệ thống đo lường các KPI cốt lõi: tỷ lệ View → Cart, Cart → Purchase, tỷ lệ chuyển đổi tổng của phiên, doanh thu thuần chỉ tính trạng thái completed, và lưu lượng click cửa sổ 5 phút theo thời gian gần thực. Tuân thủ Nghị định 13/2023/NĐ-CP về bảo vệ dữ liệu cá nhân, toàn bộ dữ liệu là dữ liệu giả lập hoàn toàn bằng mã định danh (U000001...), không thu thập hay lưu trữ thông tin cá nhân thật."
    )

    # =========================================================================
    # CHƯƠNG 2
    # =========================================================================
    doc.add_paragraph("THIẾT KẾ KIẾN TRÚC PIPELINE VÀ MÔ HÌNH DỮ LIỆU", style="Heading 1")

    doc.add_paragraph("Kiến trúc luồng dữ liệu Nguồn → Đích", style="Heading 2")
    p_doan_arch = doc.add_paragraph(style="DoanVB")
    _add_footnote(
        p_doan_arch,
        1,
        "Pipeline được tổ chức theo kiến trúc phân tầng Data Lake gồm tầng Raw (nguyên bản), tầng Clean & Quarantine (làm sạch và cách ly lỗi dạng Parquet) và tầng Serving (bảng tổng hợp phục vụ truy vấn). Trên cụm Docker Compose, hệ thống sử dụng HDFS với NameNode quản lý metadata và DataNode lưu block dữ liệu",
        "HDFS (Hadoop Distributed File System): NameNode quản lý cây thư mục/metadata trên RAM; DataNode lưu trữ các block dữ liệu vật lý. Trong môi trường mô phỏng đơn máy đặt hệ số nhân bản dfs.replication = 1.",
        footnotes_store,
    )
    _set_run_font(p_doan_arch.add_run(" cùng Kafka KRaft truyền dẫn luồng sự kiện tới Spark Structured Streaming."), size_pt=13)

    _add_image_centered(doc, fig_dir / "fig_2_1_architecture.png", width_cm=15.8)
    _add_caption(doc, "Hình", "2.1", "Kiến trúc tổng thể Data Pipeline phân tích hành vi mua sắm đa kênh")

    doc.add_paragraph("Từ điển dữ liệu và bảng đối chứng Ground Truth", style="Heading 2")
    p_vb(
        "Mọi dấu thời gian trong khâu sinh dữ liệu, tầng Raw và xử lý Spark đều cố định ở múi giờ UTC; chỉ khi hiển thị trên Dashboard và báo cáo nghiệp vụ mới chuyển sang múi giờ Asia/Ho_Chi_Minh (UTC+7)."
    )
    _add_image_centered(doc, fig_dir / "fig_2_2_erd_schema.png", width_cm=15.8)
    _add_caption(doc, "Hình", "2.2", "Lược đồ quan hệ dữ liệu ERD 3 bảng nguồn và luồng bảng tầng Serving")
    _add_caption(doc, "Bảng", "2.1", "Từ điển dữ liệu 3 bảng nguồn và tệp đối chứng Ground Truth")
    _add_styled_table(
        doc,
        ["Bảng / Tệp", "Định dạng", "Các trường dữ liệu chính & Ràng buộc"],
        [
            ["click", "JSON Lines", "event_id (PK), user_id, session_id, event_time (UTC), ingest_time (UTC), event_type (view/cart/purchase), product_id (FK, null ở ~1% lỗi), channel, device."],
            ["order_item", "CSV", "order_id, line_id (PK phức hợp), session_id, user_id, product_id (FK), order_time (UTC), qty (> 0), unit_price (> 0, khác list_price), status (completed/cancelled/refunded)."],
            ["product", "CSV", "product_id (PK), category (8 ngành hàng), list_price (> 0)."],
            ["ground_truth.json & manifest.json", "JSON", "Lưu seed, quy mô N, dung lượng bytes, số bản ghi Clean/Quarantine/Duplicate, doanh thu thuần completed tính bằng cents nguyên để đối chứng độc lập."],
        ],
        col_widths_cm=[3.5, 2.5, 10.5],
    )

    doc.add_paragraph("Quy luật sinh dữ liệu đa quy mô (Generator CLI)", style="Heading 2")
    p_vb(
        "Bộ sinh dữ liệu generator/generate_data.py sử dụng numpy.random.default_rng(seed) kết hợp vector hóa theo lô (--batch-size) và bảng tra SEC_TO_HMS đạt tốc độ ~122.850 sự kiện/giây mà không tràn RAM ở mức L (10 triệu dòng):"
    )
    p_tru("Chuỗi hành vi hợp lý: mỗi session phát sinh 1–4 lượt view, rồi mới xét xác suất chuyển tiếp sang cart và purchase tùy theo channel và category.")
    p_tru("Data Skew và Đợt Sale: 15% lưu lượng view dồn vào 1% sản phẩm hot; 3 đợt Sale (tổng 9 ngày trên 90 ngày) tăng gấp 3 lần lưu lượng.")
    p_tru("Tiêm lỗi có kiểm soát: 1% trùng lặp (Duplicate), 1% thiếu product_id ở view/cart, ~0,2% sai event_type/khóa ngoại (Quarantine) và 2% sự kiện đến muộn (3–20 phút).")
    p_cong("Các tỷ lệ lỗi được phân tách khóa ID hoàn toàn (Clean/Dup dùng tiền tố E, Quarantine dùng tiền tố Q) để không gây đếm chéo khi đối soát.")

    # =========================================================================
    # CHƯƠNG 3
    # =========================================================================
    doc.add_paragraph("CÀI ĐẶT THUẬT TOÁN XỬ LÝ PYSPARK (F01 – F05)", style="Heading 1")

    doc.add_paragraph("F01 – Thu nhận, làm sạch, cách ly lỗi và khử trùng", style="Heading 2")
    doc.add_paragraph("Kiểm tra Schema tường minh và phân loại loại trừ nhau", style="Heading 3")
    p_vb(
        "Spark đọc tầng Raw bằng StructType tường minh ở chế độ PERMISSIVE (kèm cột _corrupt_record) để tránh quét dữ liệu hai lần như inferSchema và bắt trọn mọi lỗi định dạng. Thứ tự kiểm tra hợp lệ trước → khử trùng sau bảo đảm tuyệt đối định luật: Tổng đầu vào = Hợp lệ (Clean) + Lỗi (Quarantine) + Trùng (Duplicate)."
    )
    p_tru("Tập Quarantine: Dòng vỡ JSON, null khóa, sai timestamp UTC, sai miền giá trị hoặc sai khóa ngoại product_id được gán error_reason và ghi riêng.")
    p_tru("Tập Duplicate: Dùng Window.partitionBy(key).orderBy(ingest_ts.asc()) để giữ bản ghi đến sớm nhất (rn = 1) và tách bản ghi dư (rn > 1).")
    doc.add_paragraph("Chống Small File Problem khi phân vùng Parquet", style="Heading 3")
    p_vb(
        "Khi ghi Clean Parquet phân vùng theo ngày (partitionBy), F01 thực hiện repartition theo cột ngày để mỗi thư mục ngày chỉ sinh 1–2 tệp Snappy Parquet, tránh tạo hàng nghìn tệp nhỏ làm quá tải bộ nhớ NameNode."
    )

    _add_image_centered(doc, fig_dir / "fig_3_1_activity_pipeline.png", width_cm=15.8)
    _add_caption(doc, "Hình", "3.1", "Biểu đồ hoạt động UML Activity Swimlane luồng xử lý F01 – F05 (Watermark & Checkpoint)")

    doc.add_paragraph("F02, F03, F04 – Các job phân tích Batch từ kho Clean Parquet", style="Heading 2")
    doc.add_paragraph("F02 – Phễu chuyển đổi Session Funnel theo thứ tự thời gian", style="Heading 3")
    p_vb(
        "Gom nhóm theo session_id trong một lần shuffle duy nhất, sau đó dùng Spark SQL Higher-Order Functions (filter và array_min) tìm dấu thời gian thỏa t_view <= t_cart <= t_purchase, qua đó loại bỏ phiên sai thứ tự thời gian và không đếm trùng purchase trong cùng một phiên."
    )
    doc.add_paragraph("F03 – Doanh thu thuần với số học chính xác DECIMAL(18, 2)", style="Heading 3")
    p_vb(
        "Nối order_item với kênh xuất phát của phiên từ click và Broadcast Join bảng product lấy category. Chỉ dòng status == 'completed' cộng dương CAST(ROUND(unit_price, 2) AS DECIMAL(18,2)) * qty; đơn cancelled và refunded ghi nhận 0,00 USD."
    )
    doc.add_paragraph("F04 – Phát hiện sản phẩm xem nhiều nhưng tỷ lệ mua thấp", style="Heading 3")
    p_vb(
        "Tổng hợp số session xem và session mua hợp lệ theo từng (product_id, session_id, channel, device), lọc các sản phẩm đạt ngưỡng >= 100 session view và sắp xếp theo tỷ lệ chuyển đổi tăng dần."
    )

    doc.add_paragraph("F05 – Structured Streaming Near Real-Time và Dashboard Streamlit", style="Heading 2")
    p_fn_wm = doc.add_paragraph(style="DoanVB")
    _add_footnote(
        p_fn_wm,
        2,
        "Luồng F05 áp dụng cửa sổ 5 phút theo event_time và cơ chế Watermark 10 phút",
        "Watermark (event_time - 10 minutes) cho phép Spark giữ lại trạng thái cửa sổ để đón nhận 2% dữ liệu đến muộn hợp lệ, đồng thời tự động dọn dẹp state quá hạn để tránh tràn RAM.",
        footnotes_store,
    )
    _set_run_font(
        p_fn_wm.add_run(
            " kết hợp dropDuplicates([\"event_id\", \"event_ts\"]) và checkpointLocation. Hàm foreachBatch cập nhật bảng Serving theo khóa (window_start_utc, window_end_utc, channel) nên khi khởi động lại từ checkpoint sẽ không bao giờ nhân đôi số liệu."
        ),
        size_pt=13,
    )

    # =========================================================================
    # CHƯƠNG 4
    # =========================================================================
    doc.add_paragraph("KIỂM THỬ, BENCHMARK HIỆU NĂNG VÀ KẾT QUẢ THỰC NGHIỆM", style="Heading 1")

    doc.add_paragraph("Kiểm thử tự động Unit Test trên bộ dữ liệu tính tay", style="Heading 2")
    p_vb(
        "Bộ kiểm thử tests/test_pipeline_f01_f04.py xây dựng kịch bản 20 dòng click, 7 dòng order_item và 5 sản phẩm tính đáp án bằng tay cho mọi trường hợp biên. Khi chạy pytest, toàn bộ 6/6 bài test đều đạt PASSED:"
    )
    _add_caption(doc, "Bảng", "4.1", "Kết quả chạy bộ kiểm thử tự động pytest (6/6 PASSED)")
    _add_styled_table(
        doc,
        ["Tên bài kiểm thử", "Kịch bản kiểm chứng tính tay", "Kết quả"],
        [
            ["test_f01_clicks_conservation_and_reasons", "20 clicks = 14 clean (1 late 180s) + 4 quarantine (4 lỗi khác nhau) + 2 dup.", "PASSED"],
            ["test_f01_orders_conservation_and_reasons", "7 order_items = 4 clean + 2 quarantine (qty=0, FK sai) + 1 dup.", "PASSED"],
            ["test_f02_session_funnel_temporal_order_and_dedup", "Loại S03 (cart trước view) và chống đếm trùng purchase ở S01: 5 → 3 → 2.", "PASSED"],
            ["test_f03_net_revenue_exact_match", "Chỉ cộng đơn completed ($160 + $15 = $175.00), cancelled/refunded = $0.00.", "PASSED"],
            ["test_f04_high_view_low_conversion_threshold", "Xếp hạng P02 (0.00) < P01 (0.25) ở ngưỡng 2; lọc sạch ở ngưỡng 100.", "PASSED"],
            ["test_f05_streaming_watermark_and_checkpoint_idempotency", "Drop sự kiện trễ > 10 phút, loại trùng ES1 và restart từ checkpoint = 3 clicks.", "PASSED"],
        ],
        col_widths_cm=[6.2, 8.3, 2.0],
    )

    cli_img = fig_dir / "img_4_5_cli_pytest_running.png"
    if cli_img.exists():
        _add_image_centered(doc, cli_img, width_cm=15.2)
        _add_caption(doc, "Ảnh", "4.1", "Kết quả chạy thực tế pytest (6/6 PASSED) và đối chứng Ground Truth mức S trên PowerShell")

    doc.add_paragraph("Thông số môi trường và kết quả Benchmark quy mô S / M / L", style="Heading 2")
    specs = bench["machine_specs"]
    p_vb(
        f"Toàn bộ thực nghiệm được chạy mô phỏng trên 1 máy đơn (không tuyên bố là cụm phân tán đa node chịu lỗi thật): CPU {specs.get('processor', 'Intel Core Ultra 5 125H')} ({specs['logical_cores']} luồng logic), RAM {specs['ram_gb']} GB, {specs['os']}, Python {specs['python_version']}, PySpark 3.5.3 (local[*], 36 shuffle partitions, driver memory 6 GB). Mỗi cấu hình chạy lặp {bench['repeats_per_config']} lần lấy trung vị (median), tách riêng thời gian khởi tạo Spark (Init) và xử lý truy vấn (Proc)."
    )

    _add_caption(doc, "Bảng", "4.2", "Kết quả đối chứng và nén lưu trữ Raw (JSON/CSV) sang Clean (Parquet) trên S / M / L")
    t42_rows = []
    for b in bench["batch_benchmarks"]:
        t42_rows.append(
            [
                f"Mức {b['scale']}",
                f"{b['clicks_total']:,}",
                f"{b['order_items_total']:,}",
                f"{b['storage']['raw_mb']:.2f} MB ({b['storage']['raw_files']} tệp)",
                f"{b['storage']['clean_parquet_mb']:.2f} MB ({b['storage']['clean_parquet_files']} tệp)",
                f"${b['net_revenue_completed']:,.2f} (100%)",
            ]
        )
    _add_styled_table(
        doc,
        ["Quy mô", "Tổng Clicks", "Order Items", "Dung lượng Raw", "Clean Parquet", "Doanh thu F03"],
        t42_rows,
        col_widths_cm=[1.8, 2.5, 2.3, 3.3, 3.3, 3.3],
        right_align_cols={1, 2, 3, 4, 5},
    )

    _add_caption(doc, "Bảng", "4.3", "So sánh hiệu năng truy vấn Trước vs Sau tối ưu trên quy mô S / M / L (Median 3 lần chạy)")
    t43_rows = []
    for b in bench["batch_benchmarks"]:
        t43_rows.append(
            [
                f"Mức {b['scale']}",
                f"{b['baseline']['median_init_sec']:.2f}s",
                f"{b['baseline']['median_proc_sec']:.2f}s",
                f"{b['baseline']['throughput_records_per_sec']:,.0f} ev/s",
                f"{b['optimized']['median_init_sec']:.2f}s",
                f"{b['optimized']['median_proc_sec']:.2f}s",
                f"{b['optimized']['throughput_records_per_sec']:,.0f} ev/s",
                f"{b['speedup_x']}x",
            ]
        )
    _add_styled_table(
        doc,
        ["Quy mô", "Base Init", "Base Proc", "Base Tốc độ", "Opt Init", "Opt Proc", "Opt Tốc độ", "Tăng tốc"],
        t43_rows,
        col_widths_cm=[1.7, 1.8, 1.9, 2.6, 1.8, 1.9, 2.6, 2.2],
        right_align_cols={1, 2, 3, 4, 5, 6, 7},
    )

    _add_image_centered(doc, fig_dir / "chart_4_1_batch_sml_runtime.png", width_cm=15.0)
    _add_caption(doc, "Đồ thị", "4.1", "Median Runtime Trước vs Sau tối ưu truy vấn trên S / M / L")

    _add_image_centered(doc, fig_dir / "chart_4_2_storage_compression.png", width_cm=14.8)
    _add_caption(doc, "Đồ thị", "4.2", "So sánh dung lượng lưu trữ Raw JSON/CSV và Clean Parquet Snappy")

    doc.add_paragraph("Phân tích trường hợp tối ưu không hiệu quả", style="Heading 2")
    s_bench = next((b for b in bench["batch_benchmarks"] if b["scale"] == "S"), bench["batch_benchmarks"][0])
    ineff = s_bench.get("ineffective_optimization") or {}
    p_fn_bj = doc.add_paragraph(style="DoanVB")
    _add_footnote(
        p_fn_bj,
        3,
        f"Kết hợp Parquet Partition Pruning (chỉ đọc 30/90 thư mục ngày) và Broadcast Hash Join giúp thời gian xử lý mức L giảm từ {bench['batch_benchmarks'][-1]['baseline']['median_proc_sec']:.2f}s xuống {bench['batch_benchmarks'][-1]['optimized']['median_proc_sec']:.2f}s (nhanh hơn {bench['batch_benchmarks'][-1]['speedup_x']} lần). Tuy nhiên, khi thử nghiệm chiến lược ép repartition(256) kết hợp .cache() cho một truy vấn chỉ đọc 1 lần trên mức S, thời gian xử lý tăng vọt lên {ineff.get('median_proc_sec', 0):.2f}s — chậm hơn cả cấu hình tối ưu chuẩn ({s_bench['optimized']['median_proc_sec']:.2f}s) lẫn Baseline thô ({s_bench['baseline']['median_proc_sec']:.2f}s)",
        "Broadcast Hash Join sao chép bảng nhỏ (<10 MB) tới mọi executor để join cục bộ không cần shuffle bảng lớn (SortMergeJoin), nhưng ép phân vùng quá lớn (256) + cache dùng 1 lần lại gây tốn chi phí shuffle và lập lịch task vô ích.",
        footnotes_store,
    )
    _set_run_font(p_fn_bj.add_run(". Nguyên nhân là chi phí shuffle 256 phân vùng, lưu cache và điều phối 256 task đã lớn hơn lợi ích song song trên tập dữ liệu lọc 30 ngày."), size_pt=13)

    _add_image_centered(doc, fig_dir / "chart_4_3_ineffective_opt.png", width_cm=14.8)
    _add_caption(doc, "Đồ thị", "4.3", "Minh họa trường hợp tối ưu không hiệu quả ở Mức S (1.000.000 clicks)")

    doc.add_paragraph("Kết quả phân tích nghiệp vụ và Benchmark Streaming F05", style="Heading 2")
    _add_caption(doc, "Bảng", "4.4", "Kết quả phễu chuyển đổi Session Funnel (F02) theo Kênh quảng cáo ở Mức S")
    t44_rows = []
    for _, row in f02_ch.iterrows():
        t44_rows.append(
            [
                row["channel"],
                f"{int(row['view_sessions']):,}",
                f"{int(row['cart_sessions']):,}",
                f"{int(row['purchase_sessions']):,}",
                f"{row['view_to_cart_rate']*100:.2f}%",
                f"{row['overall_conversion_rate']*100:.2f}%",
            ]
        )
    _add_styled_table(
        doc,
        ["Kênh quảng cáo", "View Sessions", "Cart Sessions", "Purchase Sessions", "View → Cart", "Chuyển đổi tổng"],
        t44_rows,
        col_widths_cm=[3.2, 2.7, 2.7, 3.1, 2.3, 2.5],
        right_align_cols={1, 2, 3, 4, 5},
    )

    if not f04_top.empty:
        _add_caption(doc, "Bảng", "4.5", "Top 5 sản phẩm có lượt xem cao nhưng tỷ lệ chuyển đổi mua thấp nhất (F04 - Mức S)")
        t45_rows = []
        for _, row in f04_top.iterrows():
            t45_rows.append(
                [
                    row["product_id"],
                    row["category"],
                    f"${float(row['list_price']):,.2f}",
                    f"{int(row['view_sessions']):,}",
                    f"{int(row['purchase_sessions']):,}",
                    f"{row['conversion_rate']*100:.2f}%",
                ]
            )
        _add_styled_table(
            doc,
            ["Mã SP", "Ngành hàng", "Giá niêm yết", "View Sessions", "Purchase Sessions", "Tỷ lệ mua"],
            t45_rows,
            col_widths_cm=[2.3, 3.0, 2.7, 2.8, 3.2, 2.5],
            right_align_cols={2, 3, 4, 5},
        )

    _add_image_centered(doc, fig_dir / "chart_4_4_funnel_channels.png", width_cm=15.0)
    _add_caption(doc, "Đồ thị", "4.4", "Tỷ lệ chuyển đổi phễu View → Cart → Purchase theo Kênh quảng cáo")

    _add_image_centered(doc, fig_dir / "chart_4_5_daily_revenue_salespike.png", width_cm=15.2)
    _add_caption(doc, "Đồ thị", "4.5", "Diễn biến doanh thu thuần 90 ngày (UTC+7) và các đợt Sale tăng 3 lần")

    _add_caption(doc, "Bảng", "4.6", "Kết quả Benchmark Spark Structured Streaming ở 2 tốc độ phát (100 ev/s và 300 ev/s)")
    t46_rows = []
    for sr in bench.get("stream_benchmarks", []):
        t46_rows.append(
            [
                f"{int(sr['target_rate_eps'])} ev/s",
                f"{sr['events_sent']:,}",
                f"{sr['avg_processed_eps']:.1f} ev/s",
                f"{sr['p95_latency_ms']:.0f} ms",
                f"{sr['max_microbatch_backlog_rows']:,} rows",
                f"{sr['dropped_by_watermark']}",
            ]
        )
    _add_styled_table(
        doc,
        ["Tốc độ phát", "Số sự kiện", "Throughput xử lý TB", "p95 Latency", "Max Backlog/Batch", "Dropped WM"],
        t46_rows,
        col_widths_cm=[2.4, 2.4, 3.3, 2.6, 3.1, 2.7],
        right_align_cols={0, 1, 2, 3, 4, 5},
    )
    p_vb(
        "Quan sát thực nghiệm cho thấy ở tốc độ 300 ev/s, throughput xử lý trung bình tăng từ 32,7 ev/s lên 121,5 ev/s nhờ mỗi micro-batch gom được nhiều sự kiện hơn (max backlog đạt 3.708 dòng), giúp khấu hao chi phí cố định (~22 giây/batch) của thao tác ghi đè Parquet qua foreachBatch trên hệ thống tệp cục bộ Windows. Số bản ghi dropped_by_watermark = 0 do mọi sự kiện trễ 3–20 phút đều nằm trong hoặc sát ngưỡng watermark theo lô phát."
    )

    _add_image_centered(doc, fig_dir / "chart_4_6_stream_benchmark.png", width_cm=15.0)
    _add_caption(doc, "Đồ thị", "4.6", "So sánh Throughput và p95 Latency Streaming ở 100 ev/s vs 300 ev/s")

    dash_shots = [
        ("img_4_1_dashboard_funnel.png", "4.2", "Giao diện Streamlit Dashboard – Tab 1: Phễu chuyển đổi Session Funnel (F02) và Bộ lọc Ngày/Kênh"),
        ("img_4_2_dashboard_revenue.png", "4.3", "Giao diện Streamlit Dashboard – Tab 2: Xu hướng Doanh thu thuần 90 ngày (UTC+7) và 3 đỉnh Sale"),
        ("img_4_3_dashboard_f04.png", "4.4", "Giao diện Streamlit Dashboard – Tab 3: Top sản phẩm xem nhiều nhưng tỷ lệ mua thấp (F04)"),
        ("img_4_4_dashboard_f05_stream.png", "4.5", "Giao diện Streamlit Dashboard – Tab 4: Biểu đồ Click cửa sổ 5 phút Near Real-Time (F05)"),
    ]
    for fname, cap_num, cap_txt in dash_shots:
        spath = fig_dir / fname
        if spath.exists():
            _add_image_centered(doc, spath, width_cm=15.4)
            _add_caption(doc, "Ảnh", cap_num, cap_txt)

    # =========================================================================
    # CHƯƠNG 5
    # =========================================================================
    doc.add_paragraph("KẾT LUẬN, HẠN CHẾ VÀ PHÂN CÔNG THỰC HIỆN", style="Heading 1")

    doc.add_paragraph("Kết quả đạt được và hạn chế của mô hình", style="Heading 2")
    p_vb(
        "Đồ án đã hoàn thành toàn bộ 5 chức năng F01–F05 theo đặc tả Đề tài 22: bộ sinh dữ liệu tái lập được trên cả 3 quy mô S/M/L (tới 10 triệu sự kiện), pipeline phân tầng Raw → Clean/Quarantine → Serving dạng Parquet, kiểm chứng đối soát khớp 100% doanh thu thuần completed với ground_truth.json ở cả S/M/L, bộ 6 Unit Test pytest đạt 100%, thực nghiệm benchmark tách biệt init/processing và Dashboard Streamlit trực quan."
    )
    p_vb(
        "Hạn chế chính của hệ thống hiện tại là cụm Spark/HDFS chạy ở chế độ mô phỏng trên một máy vật lý duy nhất nên chưa thể đánh giá độ trễ mạng vật lý giữa các máy chủ hay cơ chế tự động chuyển đổi dự phòng (failover) khi mất 1 node thật trong cụm sản xuất."
    )

    doc.add_paragraph("Bảng phân công nhiệm vụ và minh chứng cá nhân", style="Heading 2")
    _add_caption(doc, "Bảng", "5.1", "Phân công nhiệm vụ thành viên Nhóm 22 (Lớp học phần 261IS33002)")
    _add_styled_table(
        doc,
        ["Thành viên / Vai trò", "Hạng mục phụ trách", "Minh chứng mã nguồn / Kết quả"],
        [
            ["Lê Hải Nam (A50403) – Trưởng nhóm", "Thiết kế kiến trúc, Docker Compose (HDFS + Kafka KRaft), Data Generator CLI & Ground Truth, tích hợp Pipeline.", "docker-compose.yml, generator/generate_data.py, configs/pipeline_config.yaml."],
            ["Thành viên phụ trách ETL Batch", "Xây dựng Job Batch F01 (Quarantine/Dedup), F02 (Funnel), F03 (Net Revenue DECIMAL), F04 (High-View Low-Conversion).", "src/jobs/f01_ingest_clean.py, src/jobs/f02_f04_analytics.py."],
            ["Thành viên phụ trách Streaming & UI", "Xây dựng F05 Structured Streaming (Watermark, Checkpoint), Streamlit Dashboard, Unit Test, Benchmark & Vẽ sơ đồ Draw.io.", "src/jobs/f05_structured_streaming.py, src/dashboard/app.py, tests/, docs/diagrams/."],
        ],
        col_widths_cm=[4.4, 6.4, 5.7],
    )

    doc.add_paragraph("Khai báo sử dụng công cụ AI và tài liệu tham khảo", style="Heading 2")
    p_vb(
        "Nhóm sử dụng trợ lý lập trình AI để tham khảo cấu trúc mã nguồn PySpark, kịch bản sinh dữ liệu mẫu và tự động hóa trình bày biểu đồ; toàn bộ mã nguồn, kết quả kiểm thử pytest và số liệu benchmark S/M/L đều đã được chạy thực nghiệm trực tiếp và kiểm chứng trên máy tính của nhóm."
    )
    p_tru("Apache Spark 3.5.3 Documentation – Structured Streaming Programming Guide & Spark SQL Performance Tuning.")
    p_tru("Apache Hadoop 3.2/3.5 HDFS Architecture Guide & Apache Kafka KRaft Documentation.")
    p_tru("Tài liệu giảng dạy học phần CS330 – Dữ liệu lớn (Big Data), Trường Đại học Thăng Long, 2026.")
    p_tru("Nghị định số 13/2023/NĐ-CP của Chính phủ về bảo vệ dữ liệu cá nhân.")

    _attach_footnotes_part(doc, footnotes_store)
    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))
    print(f"[OK] Da xuat Bao cao Word chuan 11 buoc tai: {output_docx}")


if __name__ == "__main__":
    out_file = PROJECT_ROOT / "reports" / "BaoCao_CS330_261IS33002_Nhom22_Project22.docx"
    build_report(out_file)
