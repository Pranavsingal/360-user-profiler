from __future__ import annotations

from datetime import datetime
import io
import math
import os
import textwrap
from PIL import Image, ImageDraw, ImageFont

# A4 portrait
PAGE_W = 1080
PAGE_H = 1528
BORDER_INSET = 42
MARGIN = 96

DARK_RED = "#B91C1C"
CHART_BLUE = "#4F81BD"
CHART_RED = "#9E2A2B"
BLACK = "#111827"
MUTED = "#4B5563"

FONT_REG_CANDIDATES = [
    "C:/Windows/Fonts/segoeui.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
]
FONT_BOLD_CANDIDATES = [
    "C:/Windows/Fonts/segoeuib.ttf",
    "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
]


def _load_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = FONT_BOLD_CANDIDATES if bold else FONT_REG_CANDIDATES
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    try:
        return ImageFont.load_default(size=size)
    except TypeError:
        return ImageFont.load_default()


def _text_size(
    draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont | ImageFont.ImageFont
) -> tuple[int, int]:
    bbox = draw.textbbox((0, 0), text, font=font)
    return bbox[2] - bbox[0], bbox[3] - bbox[1]


def _draw_centered_text(
    draw: ImageDraw.ImageDraw,
    cx: int,
    y: int,
    text: str,
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    fill: str = BLACK,
    underline: bool = False,
) -> int:
    tw, th = _text_size(draw, text, font)
    tx = cx - tw // 2
    draw.text((tx, y), text, fill=fill, font=font)
    if underline:
        uy = y + th + 4
        draw.line([(tx, uy), (tx + tw, uy)], fill=fill, width=2)
    return th


def _wrap_text(
    draw: ImageDraw.ImageDraw,
    text: str,
    font: ImageFont.FreeTypeFont | ImageFont.ImageFont,
    max_width: int,
) -> list[str]:
    words = text.split()
    if not words:
        return [""]
    lines: list[str] = []
    current = words[0]
    for w in words[1:]:
        test = f"{current} {w}"
        tw, _ = _text_size(draw, test, font)
        if tw <= max_width:
            current = test
        else:
            lines.append(current)
            current = w
    lines.append(current)
    return lines


def _new_bordered_page() -> tuple[Image.Image, ImageDraw.ImageDraw]:
    img = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    draw = ImageDraw.Draw(img)
    draw.rectangle(
        (BORDER_INSET, BORDER_INSET, PAGE_W - BORDER_INSET, PAGE_H - BORDER_INSET),
        outline=DARK_RED,
        width=4,
    )
    return img, draw


def _draw_table(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    col_widths: list[int],
    rows: list[list[str]],
    header_rows: int = 1,
    row_height: int = 38,
    font_size: int = 16,
    center_cols: set[int] | None = None,
) -> int:
    f_reg = _load_font(font_size, bold=False)
    f_bold = _load_font(font_size, bold=True)
    center_cols = center_cols or set()
    cy = y
    for r_idx, row in enumerate(rows):
        is_hdr = r_idx < header_rows
        fnt = f_bold if is_hdr else f_reg
        # Compute wrapped height
        max_lines = 1
        wrapped_cells: list[list[str]] = []
        for c_idx, cell in enumerate(row):
            cw = col_widths[c_idx]
            lines = _wrap_text(draw, str(cell), fnt, cw - 16)
            wrapped_cells.append(lines)
            if len(lines) > max_lines:
                max_lines = len(lines)
        rh = max(row_height, max_lines * (font_size + 6) + 14)

        cx = x
        for c_idx, lines in enumerate(wrapped_cells):
            cw = col_widths[c_idx]
            draw.rectangle((cx, cy, cx + cw, cy + rh), fill="#FFFFFF", outline="#374151", width=1)
            total_th = len(lines) * (font_size + 5)
            ty = cy + (rh - total_th) // 2
            for line in lines:
                lw, _ = _text_size(draw, line, fnt)
                if is_hdr or c_idx in center_cols:
                    tx = cx + (cw - lw) // 2
                else:
                    tx = cx + 10
                draw.text((tx, ty), line, fill=BLACK, font=fnt)
                ty += font_size + 5
            cx += cw
        cy += rh
    return cy


def _extract_response_rates(
    rater_names: list[str], sheet2_info: list[tuple[str, str]] | None
) -> list[tuple[str, str]]:
    """Match Response Rate counts/values from Sheet 2 if available."""
    s2_map: dict[str, str] = {}
    if sheet2_info:
        for k, v in sheet2_info:
            norm = " ".join(k.strip().lower().split())
            s2_map[norm] = v

    target_labels = [
        ("Self", ["self"]),
        ("Reporting Manager", ["reporting manager", "no of reporting manager", "no. of reporting manager"]),
        ("Manager of Manager", ["manager of manager", "no of manager of manager", "no. of manager of manager"]),
        ("Peers", ["peers", "no of peers", "no. of peers", "peers avg", "peer"]),
        ("Direct Reportees", ["direct reportees", "direct reportee", "no of direct reportees", "no. of direct reportee", "direct reportee avg", "direct reportees avg"]),
    ]
    out: list[tuple[str, str]] = []
    for display, keys in target_labels:
        val = None
        for k in keys:
            if k in s2_map:
                val = s2_map[k]
                break
        if val is None:
            for s2_k, s2_v in s2_map.items():
                if any(k in s2_k for k in keys) and "avg" not in s2_k:
                    val = s2_v
                    break
        if val is None:
            for s2_k, s2_v in s2_map.items():
                if any(k in s2_k for k in keys):
                    val = s2_v
                    break
        if val is None:
            val = "1" if display == "Self" else "-"
        out.append((display, val))
    return out


def _draw_vertical_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Page 3 vertical bar chart of Overall Element Wise Scorecard."""
    draw.rounded_rectangle((x, y, x + w, y + h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=1)
    f_ax = _load_font(15, bold=False)
    f_lbl = _load_font(14, bold=False)
    f_val = _load_font(15, bold=False)

    px0 = x + 78
    py0 = y + 40
    px1 = x + w - 30
    py1 = y + h - 86
    pw = px1 - px0
    ph = py1 - py0

    max_y = 4.0
    for c in comp_stats:
        if c.get("total_avg") is not None and c["total_avg"] > 4.0:
            max_y = 5.0
            break

    steps = int(max_y * 2)
    for s in range(steps + 1):
        val = s * 0.5
        gy = int(py1 - (val / max_y) * ph)
        draw.line([(px0 - 6, gy), (px0, gy)], fill="#6B7280", width=1)
        lbl = f"{val:.2f}"
        lw, lh = _text_size(draw, lbl, f_ax)
        draw.text((px0 - 12 - lw, gy - lh // 2), lbl, fill=BLACK, font=f_ax)

    draw.line([(px0, py0), (px0, py1)], fill="#6B7280", width=1)
    draw.line([(px0, py1), (px1, py1)], fill="#6B7280", width=1)

    n = len(comp_stats)
    if n == 0:
        return
    slot_w = pw / n
    bar_w = min(58, int(slot_w * 0.45))

    for i, item in enumerate(comp_stats):
        cx = int(px0 + slot_w * (i + 0.5))
        v = item.get("total_avg")
        if v is not None:
            bh = int((min(max(v, 0.0), max_y) / max_y) * ph)
            bx0 = cx - bar_w // 2
            by0 = py1 - bh
            draw.rectangle((bx0, by0, bx0 + bar_w, py1), fill=CHART_BLUE)
            vt = f"{v:.2f}"
            vw, vh = _text_size(draw, vt, f_val)
            draw.text((cx - vw // 2, by0 - vh - 6), vt, fill=BLACK, font=f_val)

        lines = _wrap_text(draw, item["name"], f_lbl, int(slot_w - 8))[:3]
        for l_i, line in enumerate(lines):
            lw, _ = _text_size(draw, line, f_lbl)
            draw.text((cx - lw // 2, py1 + 10 + l_i * 18), line, fill=BLACK, font=f_lbl)


def _draw_spider_chart_5series(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
    rater_cols: list[str],
) -> None:
    """Page 4 5-series Spider/Radar Chart matching sample PDF."""
    draw.rounded_rectangle((x, y, x + w, y + h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=1)
    f_lbl = _load_font(14, bold=False)
    f_ring = _load_font(13, bold=False)
    f_leg = _load_font(14, bold=False)

    n = len(comp_stats)
    if n < 3:
        return

    cx = x + w // 2
    cy = y + (h - 50) // 2 + 10
    radius = min(w, h - 70) // 2 - 58
    angles = [-math.pi / 2 + (2 * math.pi * i) / n for i in range(n)]

    # Grid pentagons/hexagons 1..5
    for ring in range(1, 6):
        r = radius * (ring / 5.0)
        pts = [(cx + r * math.cos(a), cy + r * math.sin(a)) for a in angles]
        draw.polygon(pts, outline="#374151", width=1)
        draw.text((cx - 34, cy - r - 8), f"{ring:.2f}", fill=BLACK, font=f_ring)

    for i, a in enumerate(angles):
        ex = cx + radius * math.cos(a)
        ey = cy + radius * math.sin(a)
        draw.line([(cx, cy), (ex, ey)], fill="#6B7280", width=1)

        lx = cx + (radius + 26) * math.cos(a)
        ly = cy + (radius + 20) * math.sin(a)
        name = comp_stats[i]["name"]
        lw, lh = _text_size(draw, name, f_lbl)
        if abs(math.cos(a)) < 0.25:
            tx = lx - lw // 2
        elif math.cos(a) > 0:
            tx = lx
        else:
            tx = lx - lw
        ty = ly - lh // 2
        draw.text((tx, ty), name, fill=BLACK, font=f_lbl)

    series_colors = ["#3B82F6", "#DC2626", "#84CC16", "#06B6D4", "#F97316"]
    for s_idx, r_name in enumerate(rater_cols[:5]):
        col = series_colors[s_idx % len(series_colors)]
        pts = []
        for i, item in enumerate(comp_stats):
            v = (item.get("rater_scores") or {}).get(r_name)
            val = min(max(v, 0.0), 5.0) if v is not None else 0.0
            r = radius * (val / 5.0)
            pts.append((cx + r * math.cos(angles[i]), cy + r * math.sin(angles[i])))
        draw.polygon(pts, outline=col, width=3)

    # Bottom Legend
    leg_items = [(r_name, series_colors[i % len(series_colors)]) for i, r_name in enumerate(rater_cols[:5])]
    total_leg_w = sum(34 + _text_size(draw, lbl, f_leg)[0] + 18 for lbl, _ in leg_items)
    lx = cx - total_leg_w // 2
    ly = y + h - 34
    for lbl, col in leg_items:
        draw.line([(lx, ly + 8), (lx + 24, ly + 8)], fill=col, width=4)
        draw.text((lx + 30, ly), lbl, fill=BLACK, font=f_leg)
        lx += 30 + _text_size(draw, lbl, f_leg)[0] + 20


def _draw_horizontal_paired_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Page 5 horizontal grouped bar chart: All Except Self (red) vs Self (blue)."""
    draw.rounded_rectangle((x, y, x + w, y + h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=1)
    f_lbl = _load_font(14, bold=False)
    f_val = _load_font(14, bold=False)

    label_w = 240
    px0 = x + 16 + label_w
    px1 = x + w - 56
    py0 = y + 26
    py1 = y + h - 68
    pw = px1 - px0
    ph = py1 - py0

    max_x = 6.0
    for val in range(7):
        gx = int(px0 + (val / max_x) * pw)
        draw.line([(gx, py1), (gx, py1 + 5)], fill="#6B7280", width=1)
        vt = f"{val:.2f}"
        vw, _ = _text_size(draw, vt, f_lbl)
        draw.text((gx - vw // 2, py1 + 8), vt, fill=BLACK, font=f_lbl)

    draw.line([(px0, py0), (px0, py1)], fill="#6B7280", width=1)
    draw.line([(px0, py1), (px1, py1)], fill="#6B7280", width=1)

    # Reverse order top-to-bottom like sample PDF
    items = list(reversed(comp_stats))
    n = len(items)
    if n == 0:
        return
    row_h = ph / n
    bar_h = min(14, int(row_h * 0.28))

    for i, item in enumerate(items):
        cy = int(py0 + row_h * (i + 0.5))
        lbl = item["name"]
        lw, lh = _text_size(draw, lbl, f_lbl)
        draw.text((px0 - 10 - lw, cy - lh // 2), lbl, fill=BLACK, font=f_lbl)

        aes = item.get("all_except_self_avg")
        slf = item.get("self_avg")
        if aes is not None:
            bw = int((min(max(aes, 0.0), max_x) / max_x) * pw)
            draw.rectangle((px0, cy - bar_h - 1, px0 + bw, cy - 1), fill=CHART_RED)
            draw.text((px0 + bw + 6, cy - bar_h - 3), f"{aes:.2f}", fill=BLACK, font=f_val)
        if slf is not None:
            bw = int((min(max(slf, 0.0), max_x) / max_x) * pw)
            draw.rectangle((px0, cy + 1, px0 + bw, cy + bar_h + 1), fill=CHART_BLUE)
            draw.text((px0 + bw + 6, cy), f"{slf:.2f}", fill=BLACK, font=f_val)

    # Bottom Legend
    ly = y + h - 32
    cx = x + w // 2
    draw.rectangle((cx - 120, ly + 3, cx - 106, ly + 17), fill=CHART_RED)
    draw.text((cx - 100, ly), "All Except Self", fill=BLACK, font=f_lbl)
    draw.rectangle((cx + 25, ly + 3, cx + 39, ly + 17), fill=CHART_BLUE)
    draw.text((cx + 45, ly), "Self", fill=BLACK, font=f_lbl)


def _draw_single_comp_hbar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    bars: list[tuple[str, float | None]],
) -> None:
    """Pages 6-8 horizontal bar chart for a single competency across 6 categories."""
    draw.rounded_rectangle((x, y, x + w, y + h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=1)
    f_lbl = _load_font(14, bold=False)
    f_val = _load_font(14, bold=False)

    label_w = 175
    px0 = x + 16 + label_w
    px1 = x + w - 58
    py0 = y + 20
    py1 = y + h - 44
    pw = px1 - px0
    ph = py1 - py0

    max_x = 6.0
    for val in range(7):
        gx = int(px0 + (val / max_x) * pw)
        draw.line([(gx, py1), (gx, py1 + 5)], fill="#6B7280", width=1)
        vt = f"{val:.2f}"
        vw, _ = _text_size(draw, vt, f_lbl)
        draw.text((gx - vw // 2, py1 + 8), vt, fill=BLACK, font=f_lbl)

    draw.line([(px0, py0), (px0, py1)], fill="#6B7280", width=1)
    draw.line([(px0, py1), (px1, py1)], fill="#6B7280", width=1)

    items = list(reversed(bars))
    n = len(items)
    row_h = ph / max(n, 1)
    bar_h = min(18, int(row_h * 0.5))

    for i, (lbl, v) in enumerate(items):
        cy = int(py0 + row_h * (i + 0.5))
        lw, lh = _text_size(draw, lbl, f_lbl)
        draw.text((px0 - 10 - lw, cy - lh // 2), lbl, fill=BLACK, font=f_lbl)
        if v is not None:
            bw = int((min(max(v, 0.0), max_x) / max_x) * pw)
            draw.rectangle((px0, cy - bar_h // 2, px0 + bw, cy + bar_h // 2), fill=CHART_BLUE)
            draw.text((px0 + bw + 8, cy - lh // 2), f"{v:.2f}", fill=BLACK, font=f_val)


def _generate_analysis_paragraphs(comp_stats: list[dict]) -> list[str]:
    """Generate automated strengths & development commentary from scores."""
    scored = [
        (
            c["name"],
            c.get("all_except_self_avg") if c.get("all_except_self_avg") is not None else c.get("total_avg"),
            c.get("self_avg"),
            c.get("lowest_rater", ""),
        )
        for c in comp_stats
    ]
    valid = [(n, s, slf, lr) for n, s, slf, lr in scored if s is not None]
    if not valid:
        return ["No numeric scores available to analyze."]

    strengths = [n for n, s, _, _ in valid if s > 3.0]
    dev_areas = [n for n, s, _, _ in valid if s <= 3.0]
    sorted_desc = sorted(valid, key=lambda x: x[1], reverse=True)
    sorted_asc = sorted(valid, key=lambda x: x[1])

    lines: list[str] = []
    if strengths:
        lines.append(
            f"• Top Strengths: {', '.join(strengths)} scored above 3.00 (All Except Self), "
            f"led by {sorted_desc[0][0]} ({sorted_desc[0][1]:.2f})."
        )
    else:
        lines.append(
            f"• Highest Rated Area: {sorted_desc[0][0]} ({sorted_desc[0][1]:.2f}) is currently the strongest competency."
        )

    if dev_areas:
        lines.append(
            f"• Development Priorities: {', '.join(dev_areas)} scored at or below 3.00, "
            f"with {sorted_asc[0][0]} ({sorted_asc[0][1]:.2f}) requiring the most immediate focus"
            + (f" (lowest rating from {sorted_asc[0][3]})." if sorted_asc[0][3] else ".")
        )
    else:
        lines.append("• All competencies scored above 3.00; focus on sustaining excellence and mentoring peers.")

    gaps = [
        (n, slf - s, slf, s)
        for n, s, slf, _ in valid
        if slf is not None and abs(slf - s) >= 0.75
    ]
    if gaps:
        top_gap = sorted(gaps, key=lambda x: abs(x[1]), reverse=True)[0]
        direction = "higher" if top_gap[1] > 0 else "lower"
        lines.append(
            f"• Perception Alignment: In {top_gap[0]}, Self rating ({top_gap[2]:.2f}) is notably {direction} "
            f"than the All-Except-Self average ({top_gap[3]:.2f}); align expectations through targeted feedback."
        )
    return lines


def build_360_report_pages(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
    user_name: str = "",
    month_year: str = "",
    sheet2_info: list[tuple[str, str]] | None = None,
) -> list[Image.Image]:
    """Build the 13-page 360° Feedback Report matching the sample PDF structure."""
    content_w = PAGE_W - 2 * MARGIN
    cx = PAGE_W // 2
    display_name = user_name.strip() or f"Code: {user_code}"
    display_date = month_year.strip() or datetime.now().strftime("%B %Y")

    f_cover = _load_font(44, bold=False)
    f_h1_red = _load_font(28, bold=True)
    f_sec = _load_font(19, bold=True)
    f_sub = _load_font(16, bold=False)
    f_body = _load_font(16, bold=False)

    rater_cols = [name for name, _ in rater_avgs]
    if not rater_cols:
        rater_cols = ["Self", "Reporting Manager", "Manager of Manager", "Peers", "Direct Reportee"]

    pages: list[Image.Image] = []

    # ==================== PAGE 1: COVER PAGE ====================
    p1, d1 = _new_bordered_page()
    _draw_centered_text(d1, cx, 130, "Detailed 360 Degree Feedback", f_cover, fill=DARK_RED)
    _draw_centered_text(d1, cx, 210, "Report", f_cover, fill=DARK_RED)
    _draw_centered_text(d1, cx, 300, "for", f_cover, fill=DARK_RED)
    _draw_centered_text(d1, cx, 390, display_name, f_cover, fill=DARK_RED)
    _draw_centered_text(d1, cx, 1140, display_date, f_cover, fill=DARK_RED)
    pages.append(p1)

    # ==================== PAGE 2: RESPONSE RATE & RATING SCALE ====================
    p2, d2 = _new_bordered_page()
    _draw_centered_text(d2, cx, 95, "Your 360 Degree Results", f_h1_red, fill=DARK_RED, underline=True)
    d2.text((MARGIN, 185), "Response Rate", fill=BLACK, font=f_sec)
    resp_rows = _extract_response_rates(rater_cols, sheet2_info)
    _draw_table(d2, MARGIN, 240, [420, 320], resp_rows, header_rows=0, row_height=36, center_cols={0, 1})

    d2.text((MARGIN, 520), "Rating Scale Used", fill=BLACK, font=f_sec)
    scale_rows = [
        ["> 0 - 1", "(C) Poor Performance"],
        ["> 1 - 2", "(B) Below Expectations"],
        ["> 2 - 3", "(A) Meets Expectations"],
        ["> 3 - 4", "(A+) Significantly Meets Expectations"],
        ["> 4 - 5", "(E) Exceeds Expectations"],
    ]
    _draw_table(d2, MARGIN, 570, [320, 420], scale_rows, header_rows=0, row_height=36, center_cols={0, 1})
    pages.append(p2)

    # ==================== PAGE 3: OVERALL ELEMENT WISE SCORECARD ====================
    p3, d3 = _new_bordered_page()
    d3.text((MARGIN + 20, 110), "1.   Overall Element Wise Scorecard", fill=BLACK, font=f_sec)
    p3_rows = [["Element", "Average Score"]]
    for c in comp_stats:
        v = c.get("total_avg")
        p3_rows.append([c["name"], f"{v:.2f}" if v is not None else "-"])
    tbl_end = _draw_table(d3, MARGIN, 195, [540, 340], p3_rows, header_rows=1, row_height=36, center_cols={0, 1})
    _draw_vertical_bar_chart(d3, MARGIN, max(tbl_end + 90, 610), content_w, 460, comp_stats)
    pages.append(p3)

    # ==================== PAGE 4: GROUP WISE SCORECARD + SPIDER CHART ====================
    p4, d4 = _new_bordered_page()
    d4.text((MARGIN + 20, 100), "2.   Group Wise Overall Element Wise Scorecard", fill=BLACK, font=f_sec)
    display_raters = rater_cols[:5]
    p4_rows = [[""] + display_raters]
    for c in comp_stats:
        r_scores = c.get("rater_scores") or {}
        row = [c["name"]] + [
            f"{r_scores[rn]:.2f}" if r_scores.get(rn) is not None else "-"
            for rn in display_raters
        ]
        p4_rows.append(row)
    c_w0 = 300
    r_w = (content_w - c_w0) // max(len(display_raters), 1)
    tbl_end4 = _draw_table(
        d4,
        MARGIN,
        155,
        [c_w0] + [r_w] * len(display_raters),
        p4_rows,
        header_rows=1,
        row_height=36,
        font_size=14,
        center_cols=set(range(len(display_raters) + 1)),
    )
    _draw_spider_chart_5series(d4, MARGIN - 20, max(tbl_end4 + 75, 560), content_w + 40, 440, comp_stats, display_raters)
    pages.append(p4)

    # ==================== PAGE 5: ALL EXCEPT SELF SCORECARD ====================
    p5, d5 = _new_bordered_page()
    d5.text((MARGIN + 20, 100), "3.   All Except Self Scorecard – Overall Element Wise", fill=BLACK, font=f_sec)
    p5_rows = [["Element", "Self", "All Except Self"]]
    for c in comp_stats:
        slf = c.get("self_avg")
        aes = c.get("all_except_self_avg")
        p5_rows.append([
            c["name"],
            f"{slf:.2f}" if slf is not None else "-",
            f"{aes:.2f}" if aes is not None else "-",
        ])
    tbl_end5 = _draw_table(
        d5, MARGIN, 155, [480, 200, 200], p5_rows, header_rows=1, row_height=36, center_cols={0, 1, 2}
    )
    _draw_horizontal_paired_bar_chart(d5, MARGIN - 20, max(tbl_end5 + 70, 520), content_w + 40, 450, comp_stats)
    pages.append(p5)

    # ==================== PAGES 6-8: DETAILED REVIEW (2 PER PAGE) ====================
    for page_idx in range(3):
        chunk = comp_stats[page_idx * 2 : page_idx * 2 + 2]
        if not chunk:
            break
        px, dx = _new_bordered_page()
        y_cursor = 95
        if page_idx == 0:
            _draw_centered_text(dx, cx, y_cursor, "Detailed Review", f_h1_red, fill=DARK_RED, underline=True)
            y_cursor += 75

        for local_i, comp in enumerate(chunk):
            comp_num = page_idx * 2 + local_i + 1
            dx.text((MARGIN + 10, y_cursor), f"{comp_num}.   {comp['name']}", fill=BLACK, font=f_sec)
            y_cursor += 42

            r_scores = comp.get("rater_scores") or {}
            aes = comp.get("all_except_self_avg")
            cols_hdr = display_raters + ["All Except Self"]
            vals_row = [
                f"{r_scores[rn]:.2f}" if r_scores.get(rn) is not None else "-"
                for rn in display_raters
            ] + [f"{aes:.2f}" if aes is not None else "-"]

            tbl_rows = [[comp["name"]] + [""] * (len(cols_hdr) - 1), cols_hdr, vals_row]
            cw = content_w // len(cols_hdr)
            # Draw merged title row manually, then 2-row table
            dx.rectangle((MARGIN, y_cursor, MARGIN + cw * len(cols_hdr), y_cursor + 34), fill="#FFFFFF", outline="#374151", width=1)
            _draw_centered_text(dx, MARGIN + (cw * len(cols_hdr)) // 2, y_cursor + 7, comp["name"], _load_font(15, bold=True))
            tbl_end_c = _draw_table(
                dx,
                MARGIN,
                y_cursor + 34,
                [cw] * len(cols_hdr),
                [cols_hdr, vals_row],
                header_rows=1,
                row_height=34,
                font_size=14,
                center_cols=set(range(len(cols_hdr))),
            )

            bars = [(rn, r_scores.get(rn)) for rn in display_raters] + [("All Except Self", aes)]
            chart_y = tbl_end_c + 24
            _draw_single_comp_hbar_chart(dx, MARGIN - 10, chart_y, content_w + 20, 320, bars)
            y_cursor = chart_y + 365

        pages.append(px)

    # ==================== PAGE 9: TOP STRENGTHS AND DEVELOPMENT AREAS ====================
    p9, d9 = _new_bordered_page()
    d9.text((MARGIN, 95), "Top Strengths and Development Areas", fill=BLACK, font=f_sec)

    buckets = [
        ("Areas of Concern\n(0.00 - 1.00)\nC - Poor", "#FF0000", "#FFFFFF"),
        ("Immediate\nDevelopment Area\n(>1.00 - 2.00)\nB - Below", "#FFC000", BLACK),
        ("Development Area\n(>2.00 - 3.00)\nA - Meets", "#FFFF00", BLACK),
        ("Areas of Strength\n(>3.00 - 4.00)\nA+ - Significantly\nMeets", "#92D050", BLACK),
        ("Areas of\nSustainable\nStrength\n(>4.00 - 5.00)\nE - Exceeds", "#00B050", "#FFFFFF"),
    ]
    col_w9 = content_w // 5
    hdr_y9 = 155
    hdr_h9 = 126
    f_b_hdr = _load_font(14, bold=True)
    f_b_cell = _load_font(14, bold=False)

    for b_idx, (title, bg, fg) in enumerate(buckets):
        bx = MARGIN + b_idx * col_w9
        d9.rectangle((bx, hdr_y9, bx + col_w9, hdr_y9 + hdr_h9), fill=bg, outline="#374151", width=1)
        lines = title.split("\n")
        ty = hdr_y9 + 12
        for line in lines:
            lw, _ = _text_size(d9, line, f_b_hdr)
            d9.text((bx + (col_w9 - lw) // 2, ty), line, fill=fg, font=f_b_hdr)
            ty += 20

    ry9 = hdr_y9 + hdr_h9
    row_h9 = 72
    for c in comp_stats:
        score = c.get("all_except_self_avg")
        if score is None:
            score = c.get("total_avg")
        if score is None:
            b_match = -1
        elif score <= 1.0:
            b_match = 0
        elif score <= 2.0:
            b_match = 1
        elif score <= 3.0:
            b_match = 2
        elif score <= 4.0:
            b_match = 3
        else:
            b_match = 4

        for b_idx in range(5):
            bx = MARGIN + b_idx * col_w9
            d9.rectangle((bx, ry9, bx + col_w9, ry9 + row_h9), fill="#FFFFFF", outline="#374151", width=1)
            if b_idx == b_match:
                wrapped = _wrap_text(d9, c["name"], f_b_cell, col_w9 - 14)[:3]
                ty = ry9 + (row_h9 - len(wrapped) * 19) // 2
                for line in wrapped:
                    lw, _ = _text_size(d9, line, f_b_cell)
                    d9.text((bx + (col_w9 - lw) // 2, ty), line, fill=BLACK, font=f_b_cell)
                    ty += 19
        ry9 += row_h9

    ay = ry9 + 48
    d9.text((MARGIN, ay), "Analysis of the Above Results:", fill=BLACK, font=f_sec)
    ay += 38
    for para in _generate_analysis_paragraphs(comp_stats):
        for line in _wrap_text(d9, para, f_body, content_w):
            if ay > PAGE_H - 90:
                break
            d9.text((MARGIN, ay), line, fill=BLACK, font=f_body)
            ay += 24
        ay += 10
    pages.append(p9)

    # ==================== PAGE 10: INDIVIDUAL DEVELOPMENT PLAN (1 BOX) ====================
    def _draw_idp_box(draw: ImageDraw.ImageDraw, x: int, y: int, w: int) -> int:
        lbl_w = 180
        val_w = w - lbl_w
        rows_spec = [
            ("Competence", 48),
            ("Development\nNeed", 170),
            ("How to\nachieve this", 170),
            ("Target Date", 48),
        ]
        f_idp = _load_font(16, bold=True)
        cy = y
        for lbl, rh in rows_spec:
            draw.rectangle((x, cy, x + lbl_w, cy + rh), fill="#FFFFFF", outline="#374151", width=1)
            draw.rectangle((x + lbl_w, cy, x + w, cy + rh), fill="#FFFFFF", outline="#374151", width=1)
            lines = lbl.split("\n")
            ty = cy + (rh - len(lines) * 22) // 2
            for line in lines:
                lw, _ = _text_size(draw, line, f_idp)
                draw.text((x + (lbl_w - lw) // 2, ty), line, fill=BLACK, font=f_idp)
                ty += 22
            cy += rh
        return cy

    p10, d10 = _new_bordered_page()
    _draw_centered_text(d10, cx, 95, "Individual Development Plan", f_h1_red, fill=DARK_RED, underline=True)
    d10.text(
        (MARGIN, 175),
        "Detailed competency wise results (listed after this section) provides more details where necessary",
        fill=BLACK,
        font=f_sub,
    )
    _draw_idp_box(d10, MARGIN, 230, content_w)
    pages.append(p10)

    # ==================== PAGE 11: INDIVIDUAL DEVELOPMENT PLAN (2 BOXES) ====================
    p11, d11 = _new_bordered_page()
    box1_end = _draw_idp_box(d11, MARGIN, 100, content_w)
    _draw_idp_box(d11, MARGIN, box1_end + 65, content_w)
    pages.append(p11)

    # ==================== PAGE 12: NOTES ====================
    p12, d12 = _new_bordered_page()
    f_notes = _load_font(22, bold=False)
    nw, nh = _text_size(d12, "Notes:", f_notes)
    d12.text((MARGIN, 100), "Notes:", fill=DARK_RED, font=f_notes)
    d12.line([(MARGIN, 100 + nh + 3), (MARGIN + nw, 100 + nh + 3)], fill=DARK_RED, width=2)
    pages.append(p12)

    # ==================== PAGE 13: SELF-LEARNING REPOSITORY ====================
    p13, d13 = _new_bordered_page()
    _draw_centered_text(d13, cx, 95, "Self-Learning Repository", f_h1_red, fill=DARK_RED, underline=True)
    sub_txt = "Basis your areas of development please refer to this competency wise self-learning/reading that can be of help."
    sy = 165
    for line in _wrap_text(d13, sub_txt, f_sub, content_w):
        d13.text((MARGIN, sy), line, fill=BLACK, font=f_sub)
        sy += 24
    col_l = 320
    col_r = content_w - col_l
    _draw_table(
        d13,
        MARGIN,
        sy + 20,
        [col_l, col_r],
        [["Competency", "Learning Material"], ["", ""], ["", ""], ["", ""]],
        header_rows=1,
        row_height=175,
        center_cols={0, 1},
    )
    pages.append(p13)

    return pages


def save_360_report_pdf(pages: list[Image.Image], output_path: str) -> None:
    """Save rendered report pages into a single multi-page PDF."""
    if not pages:
        raise ValueError("No report pages to save.")
    rgb_pages = [p.convert("RGB") for p in pages]
    rgb_pages[0].save(
        output_path,
        "PDF",
        resolution=130.0,
        save_all=True,
        append_images=rgb_pages[1:],
    )


def render_360_report_pdf_bytes(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
    user_name: str = "",
    month_year: str = "",
    sheet2_info: list[tuple[str, str]] | None = None,
) -> bytes:
    """Render the 360-degree report and return the PDF as in-memory bytes."""
    pages = build_360_report_pages(
        user_code,
        comp_stats,
        rater_avgs,
        user_name=user_name,
        month_year=month_year,
        sheet2_info=sheet2_info,
    )
    if not pages:
        raise ValueError("No report pages to save.")
    rgb_pages = [p.convert("RGB") for p in pages]
    buf = io.BytesIO()
    rgb_pages[0].save(
        buf,
        "PDF",
        resolution=130.0,
        save_all=True,
        append_images=rgb_pages[1:],
    )
    return buf.getvalue()
