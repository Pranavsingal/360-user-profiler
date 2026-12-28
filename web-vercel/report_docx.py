"""Generate an editable 13-page 360-degree feedback Word (.docx) report."""
from __future__ import annotations

import base64
from datetime import datetime
import io
from PIL import Image, ImageDraw
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Mm, Pt, RGBColor

from logo_assets import COMPANY_LOGO_B64, GROUP_LOGO_B64
from report_pdf import (
    _draw_horizontal_grouped_bar_chart,
    _draw_single_comp_review_block,
    _draw_spider_chart_5series,
    _draw_vertical_bar_chart,
    _extract_response_rates,
)

RED_HEX = "B80000"
RED_RGB = RGBColor(0xB8, 0x00, 0x00)
BLACK_RGB = RGBColor(0x11, 0x18, 0x27)
WHITE_RGB = RGBColor(0xFF, 0xFF, 0xFF)


def _set_cell_shading(cell, fill_hex: str) -> None:
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def _set_table_borders(table, color: str = "111827", sz: int = 6) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _clear_table_borders(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
    )
    tbl_pr.append(borders)


def _set_cell_margins(cell, top: int = 80, bottom: int = 80, left: int = 110, right: int = 110) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        mar.append(node)
    tc_pr.append(mar)


def _set_row_height(row, inches_val: float, exact: bool = False) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tr_height = OxmlElement("w:trHeight")
    tr_height.set(qn("w:val"), str(int(inches_val * 1440)))
    tr_height.set(qn("w:hRule"), "exact" if exact else "atLeast")
    tr_pr.append(tr_height)


def _add_page_border(section) -> None:
    sect_pr = section._sectPr
    pg_borders = parse_xml(
        f'<w:pgBorders {nsdecls("w")} w:offsetFrom="page">'
        f'<w:top w:val="single" w:sz="24" w:space="14" w:color="{RED_HEX}"/>'
        f'<w:left w:val="single" w:sz="24" w:space="14" w:color="{RED_HEX}"/>'
        f'<w:bottom w:val="single" w:sz="24" w:space="14" w:color="{RED_HEX}"/>'
        f'<w:right w:val="single" w:sz="24" w:space="14" w:color="{RED_HEX}"/>'
        "</w:pgBorders>"
    )
    sect_pr.append(pg_borders)


def _write_cell(
    cell,
    text: str,
    *,
    bold: bool = False,
    size_pt: float = 10.5,
    color: RGBColor = BLACK_RGB,
    align: WD_ALIGN_PARAGRAPH = WD_ALIGN_PARAGRAPH.CENTER,
    fill_hex: str | None = None,
) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    _set_cell_margins(cell)
    if fill_hex:
        _set_cell_shading(cell, fill_hex)
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    run = p.add_run(text)
    run.bold = bold
    run.font.name = "Calibri"
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color


def _add_heading(
    doc: Document,
    text: str,
    *,
    size_pt: float = 14,
    bold: bool = True,
    color: RGBColor = BLACK_RGB,
    center: bool = False,
    underline: bool = False,
    space_before: float = 4,
    space_after: float = 8,
):
    p = doc.add_paragraph()
    if center:
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    run = p.add_run(text)
    run.bold = bold
    run.underline = underline
    run.font.name = "Calibri"
    run.font.size = Pt(size_pt)
    run.font.color.rgb = color
    return p


def _chart_png_stream(width: int, height: int, draw_fn) -> io.BytesIO:
    img = Image.new("RGB", (width, height), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    draw_fn(draw)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)
    return buf


def _bucket_idx(score: float | None) -> int:
    if score is None:
        return 2
    if score <= 1.0:
        return 0
    if score <= 2.0:
        return 1
    if score <= 3.0:
        return 2
    if score <= 4.0:
        return 3
    return 4


def _add_idp_table(doc: Document, box_height_scale: float = 1.0) -> None:
    tbl = doc.add_table(rows=4, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    _set_table_borders(tbl, sz=6)

    specs = [
        ("Competence", 0.34),
        ("Development Need", 1.28 * box_height_scale),
        ("How to achieve this", 1.28 * box_height_scale),
        ("Target Date", 0.34),
    ]
    for r_idx, (label, rh) in enumerate(specs):
        row = tbl.rows[r_idx]
        _set_row_height(row, rh, exact=True)
        row.cells[0].width = Inches(1.45)
        row.cells[1].width = Inches(5.15)
        _write_cell(row.cells[0], label, bold=True, size_pt=10.5)
        _write_cell(row.cells[1], "", bold=False, size_pt=10.5, align=WD_ALIGN_PARAGRAPH.LEFT)


def render_360_report_docx_bytes(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
    user_name: str = "",
    month_year: str = "",
    sheet2_info: list[tuple[str, str]] | None = None,
) -> bytes:
    """Render the full 13-page 360-degree feedback report as an editable .docx file."""
    doc = Document()
    section = doc.sections[0]
    section.page_width = Mm(210)
    section.page_height = Mm(297)
    section.top_margin = Inches(0.85)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.8)
    section.right_margin = Inches(0.8)
    section.header_distance = Inches(0.32)
    section.footer_distance = Inches(0.3)
    _add_page_border(section)

    # Header with RSWM Limited (left) and LNJ Bhilwara Group (right) logos on every page
    hdr = section.header
    hp0 = hdr.paragraphs[0]
    hp0.paragraph_format.space_before = Pt(0)
    hp0.paragraph_format.space_after = Pt(0)
    htbl = hdr.add_table(rows=1, cols=2, width=Inches(6.6))
    htbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    _clear_table_borders(htbl)
    c_l, c_r = htbl.rows[0].cells[0], htbl.rows[0].cells[1]
    c_l.width = Inches(3.3)
    c_r.width = Inches(3.3)
    p_l = c_l.paragraphs[0]
    p_l.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p_l.paragraph_format.space_after = Pt(0)
    if COMPANY_LOGO_B64:
        p_l.add_run().add_picture(io.BytesIO(base64.b64decode(COMPANY_LOGO_B64)), width=Inches(1.4))
    p_r = c_r.paragraphs[0]
    p_r.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_r.paragraph_format.space_after = Pt(0)
    if GROUP_LOGO_B64:
        p_r.add_run().add_picture(io.BytesIO(base64.b64decode(GROUP_LOGO_B64)), width=Inches(1.15))

    # Page 1: Cover Page
    display_name = user_name.strip() or f"Code: {user_code}"
    display_date = month_year.strip() or datetime.now().strftime("%B %Y")
    _add_heading(doc, "Detailed 360 Degree Feedback", size_pt=28, bold=False, color=RED_RGB, center=True, space_before=54, space_after=12)
    _add_heading(doc, "Report", size_pt=28, bold=False, color=RED_RGB, center=True, space_before=4, space_after=18)
    _add_heading(doc, "for", size_pt=28, bold=False, color=RED_RGB, center=True, space_before=4, space_after=18)
    _add_heading(doc, display_name, size_pt=28, bold=False, color=RED_RGB, center=True, space_before=4, space_after=210)
    _add_heading(doc, display_date, size_pt=28, bold=False, color=RED_RGB, center=True, space_before=24, space_after=0)

    # Page 2: Your 360 Degree Results
    doc.add_page_break()
    _add_heading(doc, "Your 360 Degree Results", size_pt=18, bold=True, color=RED_RGB, center=True, underline=True, space_before=4, space_after=16)
    _add_heading(doc, "Response Rate", size_pt=13, bold=True, space_before=6, space_after=8)
    resp_rows = _extract_response_rates(sheet2_info)
    t_resp = doc.add_table(rows=len(resp_rows), cols=2)
    t_resp.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_resp.autofit = False
    _set_table_borders(t_resp, sz=8)
    for idx, (lbl, val) in enumerate(resp_rows):
        row = t_resp.rows[idx]
        _set_row_height(row, 0.36)
        row.cells[0].width = Inches(3.3)
        row.cells[1].width = Inches(3.3)
        _write_cell(row.cells[0], lbl, size_pt=11)
        _write_cell(row.cells[1], val, size_pt=11)

    _add_heading(doc, "Rating Scale Used", size_pt=13, bold=True, space_before=28, space_after=8)
    scale_rows = [
        ("> 0 - 1", "(C) Poor Performance"),
        ("> 1 - 2", "(B) Below Expectations"),
        ("> 2 - 3", "(A) Meets Expectations"),
        ("> 3 - 4", "(A+) Significantly Meets Expectations"),
        ("> 4 - 5", "(E) Exceeds Expectations"),
    ]
    t_scale = doc.add_table(rows=len(scale_rows), cols=2)
    t_scale.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_scale.autofit = False
    _set_table_borders(t_scale, sz=6)
    for idx, (rng, desc) in enumerate(scale_rows):
        row = t_scale.rows[idx]
        _set_row_height(row, 0.36)
        row.cells[0].width = Inches(3.3)
        row.cells[1].width = Inches(3.3)
        _write_cell(row.cells[0], rng, size_pt=11)
        _write_cell(row.cells[1], desc, size_pt=11)

    # Page 3: 1. Overall Element Wise Scorecard
    doc.add_page_break()
    _add_heading(doc, "1.   Overall Element Wise Scorecard", size_pt=13.5, bold=True, space_before=4, space_after=10)
    t_p3 = doc.add_table(rows=1 + len(comp_stats), cols=2)
    t_p3.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p3.autofit = False
    _set_table_borders(t_p3, sz=6)
    _set_row_height(t_p3.rows[0], 0.34)
    t_p3.rows[0].cells[0].width = Inches(3.8)
    t_p3.rows[0].cells[1].width = Inches(2.8)
    _write_cell(t_p3.rows[0].cells[0], "Element", bold=True, size_pt=11)
    _write_cell(t_p3.rows[0].cells[1], "Average Score", bold=True, size_pt=11)
    for idx, c in enumerate(comp_stats, start=1):
        row = t_p3.rows[idx]
        _set_row_height(row, 0.34)
        row.cells[0].width = Inches(3.8)
        row.cells[1].width = Inches(2.8)
        v = c.get("total_avg")
        _write_cell(row.cells[0], c["name"], size_pt=11)
        _write_cell(row.cells[1], f"{v:.2f}" if v is not None else "-", size_pt=11)

    p3_chart = _chart_png_stream(900, 480, lambda d: _draw_vertical_bar_chart(d, 6, 6, 888, 468, comp_stats))
    p_img3 = doc.add_paragraph()
    p_img3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img3.paragraph_format.space_before = Pt(22)
    p_img3.add_run().add_picture(p3_chart, width=Inches(6.5))

    # Page 4: 2. Overall Competency Wise Scorecard
    doc.add_page_break()
    _add_heading(doc, "2.   Overall Competency Wise Scorecard", size_pt=13.5, bold=True, space_before=4, space_after=10)
    rater_cols = [name for name, _ in rater_avgs][:5] or [
        "Self", "Reporting Manager", "Manager of Manager", "Peers", "Direct Reportee"
    ]
    t_p4 = doc.add_table(rows=1 + len(comp_stats), cols=1 + len(rater_cols))
    t_p4.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p4.autofit = False
    _set_table_borders(t_p4, sz=6)
    c_w0 = 2.1
    r_w = (6.6 - c_w0) / max(len(rater_cols), 1)
    _set_row_height(t_p4.rows[0], 0.38)
    t_p4.rows[0].cells[0].width = Inches(c_w0)
    _write_cell(t_p4.rows[0].cells[0], "", bold=True, size_pt=9.5)
    for ci, rn in enumerate(rater_cols):
        t_p4.rows[0].cells[ci + 1].width = Inches(r_w)
        _write_cell(t_p4.rows[0].cells[ci + 1], rn, bold=True, size_pt=9.5)
    for r_idx, c in enumerate(comp_stats, start=1):
        row = t_p4.rows[r_idx]
        _set_row_height(row, 0.34)
        row.cells[0].width = Inches(c_w0)
        _write_cell(row.cells[0], c["name"], size_pt=9.5)
        r_scores = c.get("rater_scores") or {}
        for ci, rn in enumerate(rater_cols):
            row.cells[ci + 1].width = Inches(r_w)
            val = r_scores.get(rn)
            _write_cell(row.cells[ci + 1], f"{val:.2f}" if val is not None else "-", size_pt=9.5)

    p4_chart = _chart_png_stream(910, 480, lambda d: _draw_spider_chart_5series(d, 5, 5, 900, 470, comp_stats, rater_cols))
    p_img4 = doc.add_paragraph()
    p_img4.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img4.paragraph_format.space_before = Pt(18)
    p_img4.add_run().add_picture(p4_chart, width=Inches(6.6))

    # Page 5: 3. All Except Self Scorecard – Overall Competency Wise
    doc.add_page_break()
    _add_heading(doc, "3.   All Except Self Scorecard \u2013 Overall Competency Wise", size_pt=13.5, bold=True, space_before=4, space_after=10)
    t_p5 = doc.add_table(rows=1 + len(comp_stats), cols=3)
    t_p5.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p5.autofit = False
    _set_table_borders(t_p5, sz=6)
    _set_row_height(t_p5.rows[0], 0.34)
    p5_widths = [3.6, 1.5, 1.5]
    for ci, hdr_txt in enumerate(["Element", "Self", "All Except Self"]):
        t_p5.rows[0].cells[ci].width = Inches(p5_widths[ci])
        _write_cell(t_p5.rows[0].cells[ci], hdr_txt, bold=True, size_pt=10.5)
    for r_idx, c in enumerate(comp_stats, start=1):
        row = t_p5.rows[r_idx]
        _set_row_height(row, 0.34)
        sv = c.get("self_avg")
        av = c.get("all_except_self_avg")
        vals = [c["name"], f"{sv:.2f}" if sv is not None else "-", f"{av:.2f}" if av is not None else "-"]
        for ci, txt in enumerate(vals):
            row.cells[ci].width = Inches(p5_widths[ci])
            _write_cell(row.cells[ci], txt, size_pt=10.5)

    p5_chart = _chart_png_stream(910, 490, lambda d: _draw_horizontal_grouped_bar_chart(d, 5, 5, 900, 480, comp_stats))
    p_img5 = doc.add_paragraph()
    p_img5.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img5.paragraph_format.space_before = Pt(22)
    p_img5.add_run().add_picture(p5_chart, width=Inches(6.6))

    # Pages 6-8: Detailed Review (2 competencies per page)
    for pg_offset in range(3):
        c_start = pg_offset * 2
        chunk = comp_stats[c_start : c_start + 2]
        if not chunk:
            continue
        doc.add_page_break()
        if pg_offset == 0:
            _add_heading(doc, "Detailed Review", size_pt=18, bold=True, color=RED_RGB, center=True, underline=True, space_before=2, space_after=8)
        for sub_idx, comp in enumerate(chunk):
            block_img = _chart_png_stream(
                910,
                405,
                lambda d, c_idx=c_start + sub_idx + 1, c_obj=comp: _draw_single_comp_review_block(
                    d, 12, 8, 886, c_idx, c_obj
                ),
            )
            p_blk = doc.add_paragraph()
            p_blk.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_blk.paragraph_format.space_before = Pt(4 if sub_idx == 0 else 10)
            p_blk.paragraph_format.space_after = Pt(2)
            p_blk.add_run().add_picture(block_img, width=Inches(6.6))

    # Page 9: Top Strengths and Development Areas (table + Analysis heading only)
    doc.add_page_break()
    _add_heading(doc, "Top Strengths and Development Areas", size_pt=13.5, bold=True, space_before=4, space_after=10)
    p9_cols = [
        ("Areas of Concern\n(0.00 - 1.00)\nC - Poor", "FF0000", WHITE_RGB),
        ("Immediate\nDevelopment Area\n(>1.00 - 2.00)\nB - Below", "FFC000", BLACK_RGB),
        ("Development Area\n(>2.00 - 3.00)\nA - Meets", "FFFF00", BLACK_RGB),
        ("Areas of Strength\n(>3.00 - 4.00)\nA+ - Significantly Meets", "92D050", BLACK_RGB),
        ("Areas of Sustainable\nStrength\n(>4.00 - 5.00)\nE - Exceeds", "00B050", WHITE_RGB),
    ]
    t_p9 = doc.add_table(rows=1 + len(comp_stats), cols=5)
    t_p9.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p9.autofit = False
    _set_table_borders(t_p9, sz=6)
    _set_row_height(t_p9.rows[0], 0.95)
    for ci, (hdr_txt, bg, fg) in enumerate(p9_cols):
        t_p9.rows[0].cells[ci].width = Inches(1.32)
        _write_cell(t_p9.rows[0].cells[ci], hdr_txt, bold=True, size_pt=9.5, color=fg, fill_hex=bg)
    for r_idx, c in enumerate(comp_stats, start=1):
        row = t_p9.rows[r_idx]
        _set_row_height(row, 0.54)
        b_idx = _bucket_idx(c.get("total_avg"))
        for ci in range(5):
            row.cells[ci].width = Inches(1.32)
            _write_cell(row.cells[ci], c["name"] if ci == b_idx else "", size_pt=9.5)

    _add_heading(doc, "Analysis of the Above Results:", size_pt=12, bold=True, space_before=24, space_after=6)

    # Page 10: Individual Development Plan (2 boxes)
    doc.add_page_break()
    _add_heading(doc, "Individual Development Plan", size_pt=18, bold=True, color=RED_RGB, center=True, underline=True, space_before=2, space_after=8)
    _add_heading(
        doc,
        "Detailed competency wise results (listed after this section) provides more details where necessary",
        size_pt=10.5,
        bold=False,
        space_before=2,
        space_after=10,
    )
    _add_idp_table(doc, box_height_scale=0.98)
    p_sp = doc.add_paragraph()
    p_sp.paragraph_format.space_before = Pt(8)
    p_sp.paragraph_format.space_after = Pt(8)
    _add_idp_table(doc, box_height_scale=0.98)

    # Page 11: Individual Development Plan (1 box)
    doc.add_page_break()
    _add_idp_table(doc, box_height_scale=1.0)

    # Page 12: Notes:
    doc.add_page_break()
    _add_heading(doc, "Notes:", size_pt=15, bold=False, color=RED_RGB, underline=True, space_before=4, space_after=12)

    # Page 13: Self-Learning Repository
    doc.add_page_break()
    _add_heading(doc, "Self-Learning Repository", size_pt=18, bold=True, color=RED_RGB, center=True, underline=True, space_before=2, space_after=8)
    _add_heading(
        doc,
        "Basis your areas of development please refer to this competency wise self-learning/reading that can be of help.",
        size_pt=10.5,
        bold=False,
        space_before=2,
        space_after=12,
    )
    t_p13 = doc.add_table(rows=4, cols=2)
    t_p13.alignment = WD_TABLE_ALIGNMENT.CENTER
    t_p13.autofit = False
    _set_table_borders(t_p13, sz=6)
    _set_row_height(t_p13.rows[0], 0.36)
    t_p13.rows[0].cells[0].width = Inches(2.2)
    t_p13.rows[0].cells[1].width = Inches(4.4)
    _write_cell(t_p13.rows[0].cells[0], "Competency", bold=True, size_pt=10.5)
    _write_cell(t_p13.rows[0].cells[1], "Learning Material", bold=True, size_pt=10.5)
    for r_idx in range(1, 4):
        row = t_p13.rows[r_idx]
        _set_row_height(row, 1.55, exact=True)
        row.cells[0].width = Inches(2.2)
        row.cells[1].width = Inches(4.4)
        _write_cell(row.cells[0], "", size_pt=10.5)
        _write_cell(row.cells[1], "", size_pt=10.5)

    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()
