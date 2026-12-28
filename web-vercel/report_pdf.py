from __future__ import annotations

import base64
from datetime import datetime
import io
import math
import os
from PIL import Image, ImageDraw, ImageFont

from logo_assets import COMPANY_LOGO_B64, GROUP_LOGO_B64

# A4 portrait
PAGE_W = 1080
PAGE_H = 1528
BORDER_INSET = 42
BORDER_COLOR = "#B80000"
ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
LOGO_LEFT_PATH = os.path.join(ASSETS_DIR, "company_logo.png")
LOGO_RIGHT_PATH = os.path.join(ASSETS_DIR, "group_logo.png")

_LOGO_CACHE: dict[tuple[str, int], Image.Image] = {}


def _get_logo(kind: str, target_w: int) -> Image.Image | None:
    key = (kind, target_w)
    if key in _LOGO_CACHE:
        return _LOGO_CACHE[key]
    b64 = COMPANY_LOGO_B64 if kind == "left" else GROUP_LOGO_B64
    path = LOGO_LEFT_PATH if kind == "left" else LOGO_RIGHT_PATH
    img: Image.Image | None = None
    if b64:
        img = Image.open(io.BytesIO(base64.b64decode(b64))).convert("RGBA")
    elif os.path.exists(path):
        img = Image.open(path).convert("RGBA")
    if img is None:
        return None
    w, h = img.size
    if w != target_w:
        target_h = max(1, int(h * (target_w / w)))
        img = img.resize((target_w, target_h), Image.Resampling.LANCZOS)
    _LOGO_CACHE[key] = img
    return img


def _new_report_page(
    logo_x: int = 64,
    logo_y: int = 60,
    left_logo_w: int = 180,
    right_logo_w: int = 120,
) -> tuple[Image.Image, ImageDraw.ImageDraw]:
    """Create a fresh A4 report page with the red border and top-left / top-right logos."""
    page = Image.new("RGB", (PAGE_W, PAGE_H), "#FFFFFF")
    draw = ImageDraw.Draw(page)
    draw.rectangle(
        (BORDER_INSET, BORDER_INSET, PAGE_W - BORDER_INSET, PAGE_H - BORDER_INSET),
        outline=BORDER_COLOR,
        width=5,
    )
    logo_l = _get_logo("left", left_logo_w)
    if logo_l is not None:
        page.paste(logo_l, (logo_x, logo_y), logo_l)
    logo_r = _get_logo("right", right_logo_w)
    if logo_r is not None:
        page.paste(logo_r, (PAGE_W - logo_x - right_logo_w, logo_y - 4), logo_r)
    return page, draw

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


MARGIN = 96
BLACK = "#111827"
CHART_BLUE = "#4F81BD"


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
) -> None:
    tw, th = _text_size(draw, text, font)
    tx = cx - tw // 2
    draw.text((tx, y), text, fill=fill, font=font)
    if underline:
        uy = y + th + 4
        draw.line([(tx, uy), (tx + tw, uy)], fill=fill, width=2)


def _draw_simple_table(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    col_widths: list[int],
    rows: list[list[str]],
    row_height: int = 44,
    font_size: int = 17,
    border_width: int = 2,
    header_rows: int = 0,
) -> int:
    f_reg = _load_font(font_size, bold=False)
    f_bold = _load_font(font_size, bold=True)
    cy = y
    for r_idx, row in enumerate(rows):
        fnt = f_bold if r_idx < header_rows else f_reg
        wrapped_cells = [_wrap_text(draw, str(cell), fnt, col_widths[c_idx] - 12) for c_idx, cell in enumerate(row)]
        max_lines = max((len(lines) for lines in wrapped_cells), default=1)
        rh = max(row_height, max_lines * (font_size + 5) + 14)
        cx = x
        for c_idx, lines in enumerate(wrapped_cells):
            cw = col_widths[c_idx]
            draw.rectangle((cx, cy, cx + cw, cy + rh), fill="#FFFFFF", outline="#111827", width=border_width)
            total_th = len(lines) * (font_size + 5)
            ty = cy + (rh - total_th) // 2
            for line in lines:
                tw, _ = _text_size(draw, line, fnt)
                draw.text((cx + (cw - tw) // 2, ty), line, fill=BLACK, font=fnt)
                ty += font_size + 5
            cx += cw
        cy += rh
    return cy


def _draw_spider_chart_5series(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
    rater_cols: list[str],
) -> None:
    """5-series Spider/Radar Chart plotted from the Page 4 table values."""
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

    leg_items = [(r_name, series_colors[i % len(series_colors)]) for i, r_name in enumerate(rater_cols[:5])]
    total_leg_w = sum(34 + _text_size(draw, lbl, f_leg)[0] + 18 for lbl, _ in leg_items)
    lx = cx - total_leg_w // 2
    ly = y + h - 34
    for lbl, col in leg_items:
        draw.line([(lx, ly + 8), (lx + 24, ly + 8)], fill=col, width=4)
        draw.text((lx + 30, ly), lbl, fill=BLACK, font=f_leg)
        lx += 30 + _text_size(draw, lbl, f_leg)[0] + 20


def _draw_vertical_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Vertical bar chart of Overall Element Wise Scorecard."""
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


def _extract_response_rates(sheet2_info: list[tuple[str, str]] | None) -> list[list[str]]:
    s2_map: dict[str, str] = {}
    if sheet2_info:
        for k, v in sheet2_info:
            s2_map[" ".join(k.strip().lower().split())] = v

    targets = [
        ("Self", ["self"]),
        ("Reporting Manager", ["reporting manager", "no of reporting manager", "no. of reporting manager"]),
        ("Manager of Manager", ["manager of manager", "no of manager of manager", "no. of manager of manager"]),
        ("Peers", ["peers", "no of peers", "no. of peers", "peers avg", "peer"]),
        ("Direct Reportees", ["direct reportees", "direct reportee", "no of direct reportees", "no. of direct reportee", "direct reportee avg"]),
    ]
    rows: list[list[str]] = []
    for label, keys in targets:
        val = None
        for k in keys:
            if k in s2_map:
                val = s2_map[k]
                break
        if val is None:
            for s2_k, s2_v in s2_map.items():
                if any(k in s2_k for k in keys):
                    val = s2_v
                    break
        rows.append([label, val if val is not None else "-"])
    return rows


def _draw_horizontal_grouped_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a horizontal grouped bar chart comparing All Except Self (red) vs Self (blue)."""
    draw.rounded_rectangle((x, y, x + w, y + h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=2)
    f_lbl = _load_font(14, bold=False)
    f_val = _load_font(13, bold=False)
    f_leg = _load_font(14, bold=False)

    items = list(comp_stats)
    if not items:
        return

    # Measure longest label to size the left label margin cleanly
    max_lbl_w = max(_text_size(draw, c["name"], f_lbl)[0] for c in items)
    left_pad = min(max(max_lbl_w + 26, 200), int(w * 0.44))
    plot_x0 = x + left_pad
    plot_x1 = x + w - 42
    plot_y0 = y + 26
    plot_y1 = y + h - 78
    plot_w = max(1, plot_x1 - plot_x0)
    plot_h = max(1, plot_y1 - plot_y0)

    max_val = 6.0
    # Axes
    draw.line([(plot_x0, plot_y0), (plot_x0, plot_y1)], fill="#6B7280", width=1)
    draw.line([(plot_x0, plot_y1), (plot_x1, plot_y1)], fill="#6B7280", width=1)

    for tick in range(0, 7):
        tx = int(plot_x0 + (tick / max_val) * plot_w)
        draw.line([(tx, plot_y1), (tx, plot_y1 + 5)], fill="#6B7280", width=1)
        t_str = f"{tick}.00"
        tw, _ = _text_size(draw, t_str, f_lbl)
        draw.text((tx - tw // 2, plot_y1 + 10), t_str, fill=BLACK, font=f_lbl)

    n = len(items)
    row_step = plot_h / n
    bar_h = max(10, min(18, int(row_step * 0.28)))
    red_fill = "#C0504D"
    blue_fill = CHART_BLUE

    # Draw from bottom to top (first competency at bottom, matching Excel horizontal bar chart)
    for idx, c in enumerate(items):
        cy_center = plot_y1 - (idx + 0.5) * row_step
        # Y-axis tick at category boundary
        tick_y = int(plot_y1 - (idx + 1) * row_step)
        draw.line([(plot_x0 - 5, tick_y), (plot_x0, tick_y)], fill="#6B7280", width=1)

        # Label (wrap if very long)
        lbl = c["name"]
        lw, lh = _text_size(draw, lbl, f_lbl)
        if lw <= left_pad - 24:
            draw.text((plot_x0 - lw - 12, int(cy_center - lh // 2)), lbl, fill=BLACK, font=f_lbl)
        else:
            lines = _wrap_text(draw, lbl, f_lbl, left_pad - 24)[:2]
            ly = int(cy_center - (len(lines) * 18) // 2)
            for line in lines:
                llw, _ = _text_size(draw, line, f_lbl)
                draw.text((plot_x0 - llw - 12, ly), line, fill=BLACK, font=f_lbl)
                ly += 18

        all_exc = float(c.get("all_except_self_avg") or 0.0)
        self_val = float(c.get("self_avg") or 0.0)

        # Top bar: All Except Self (red)
        top_y0 = int(cy_center - bar_h)
        top_y1 = int(cy_center)
        w_red = max(0, int((min(all_exc, max_val) / max_val) * plot_w))
        if w_red > 0:
            draw.rectangle((plot_x0, top_y0, plot_x0 + w_red, top_y1), fill=red_fill)
        v_red = f"{all_exc:.2f}"
        _, vh = _text_size(draw, v_red, f_val)
        draw.text((plot_x0 + w_red + 6, top_y0 + (bar_h - vh) // 2), v_red, fill=BLACK, font=f_val)

        # Bottom bar: Self (blue)
        bot_y0 = top_y1
        bot_y1 = int(cy_center + bar_h)
        w_blue = max(0, int((min(self_val, max_val) / max_val) * plot_w))
        if w_blue > 0:
            draw.rectangle((plot_x0, bot_y0, plot_x0 + w_blue, bot_y1), fill=blue_fill)
        v_blue = f"{self_val:.2f}"
        _, vh = _text_size(draw, v_blue, f_val)
        draw.text((plot_x0 + w_blue + 6, bot_y0 + (bar_h - vh) // 2), v_blue, fill=BLACK, font=f_val)

    # Bottom Legend: All Except Self (red) & Self (blue)
    leg_y = y + h - 34
    cx_leg = x + w // 2
    t1 = "All Except Self"
    t2 = "Self"
    w1, _ = _text_size(draw, t1, f_leg)
    w2, _ = _text_size(draw, t2, f_leg)
    total_leg_w = 14 + 8 + w1 + 28 + 14 + 8 + w2
    lx = cx_leg - total_leg_w // 2
    draw.rectangle((lx, leg_y + 2, lx + 12, leg_y + 14), fill=red_fill)
    draw.text((lx + 18, leg_y), t1, fill=BLACK, font=f_leg)
    lx2 = lx + 18 + w1 + 24
    draw.rectangle((lx2, leg_y + 2, lx2 + 12, leg_y + 14), fill=blue_fill)
    draw.text((lx2 + 18, leg_y), t2, fill=BLACK, font=f_leg)


def _draw_single_comp_review_block(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    idx_num: int,
    comp: dict,
) -> int:
    """Draw one competency's Detailed Review heading, 6-col table, and horizontal bar chart."""
    f_sec = _load_font(19, bold=True)
    f_tbl_title = _load_font(16, bold=False)
    f_tbl_hdr = _load_font(14, bold=True)
    f_tbl_val = _load_font(15, bold=False)
    f_lbl = _load_font(13, bold=False)
    f_val = _load_font(12, bold=False)

    comp_name = comp["name"]
    draw.text((x, y), f"{idx_num}.   {comp_name}", fill=BLACK, font=f_sec)

    # 6-column table
    ty = y + 40
    col_w = w // 6
    col_widths = [col_w] * 5 + [w - 5 * col_w]

    # Row 0: merged light-grey header with competency name
    r0_h = 30
    draw.rectangle((x, ty, x + w, ty + r0_h), fill="#EDEDED", outline="#111827", width=1)
    nw, nh = _text_size(draw, comp_name, f_tbl_title)
    draw.text((x + (w - nw) // 2, ty + (r0_h - nh) // 2), comp_name, fill=BLACK, font=f_tbl_title)
    ty += r0_h

    # Row 1: 6 rater headers
    hdrs = [
        ["Self"],
        ["Reporting", "Manager"],
        ["Manager of", "Manager"],
        ["Peers"],
        ["Direct", "Reportees"],
        ["All Except", "Self"],
    ]
    r1_h = 44
    cx_col = x
    for ci, lines in enumerate(hdrs):
        cw = col_widths[ci]
        draw.rectangle((cx_col, ty, cx_col + cw, ty + r1_h), fill="#FFFFFF", outline="#111827", width=1)
        ly = ty + (r1_h - len(lines) * 18) // 2
        for line in lines:
            lw, _ = _text_size(draw, line, f_tbl_hdr)
            draw.text((cx_col + (cw - lw) // 2, ly), line, fill=BLACK, font=f_tbl_hdr)
            ly += 18
        cx_col += cw
    ty += r1_h

    # Extract values in exact order
    r_scores = comp.get("rater_scores") or {}
    v_self = r_scores.get("Self")
    v_rm = r_scores.get("Reporting Manager")
    v_mom = r_scores.get("Manager of Manager")
    v_peers = r_scores.get("Peers")
    v_dr = r_scores.get("Direct Reportees")
    if v_dr is None:
        v_dr = r_scores.get("Direct Reportee")
    v_aes = comp.get("all_except_self_avg")

    vals = [v_self, v_rm, v_mom, v_peers, v_dr, v_aes]
    r2_h = 34
    cx_col = x
    for ci, val in enumerate(vals):
        cw = col_widths[ci]
        draw.rectangle((cx_col, ty, cx_col + cw, ty + r2_h), fill="#FFFFFF", outline="#111827", width=1)
        txt = f"{float(val):.2f}" if val is not None else "-"
        tw, th = _text_size(draw, txt, f_tbl_val)
        draw.text((cx_col + (cw - tw) // 2, ty + (r2_h - th) // 2), txt, fill=BLACK, font=f_tbl_val)
        cx_col += cw
    ty += r2_h

    # Rounded-border horizontal bar chart below table
    ch_x = x - 10
    ch_y = ty + 22
    ch_w = w + 20
    ch_h = 245
    draw.rounded_rectangle((ch_x, ch_y, ch_x + ch_w, ch_y + ch_h), radius=14, fill="#FFFFFF", outline="#9CA3AF", width=2)

    series = [
        ("Self", float(v_self or 0.0)),
        ("Reporting Manager", float(v_rm or 0.0)),
        ("Manager of Manager", float(v_mom or 0.0)),
        ("Peers", float(v_peers or 0.0)),
        ("Direct Reportees", float(v_dr or 0.0)),
        ("All Except Self", float(v_aes or 0.0)),
    ]

    left_pad = 190
    plot_x0 = ch_x + left_pad
    plot_x1 = ch_x + ch_w - 48
    plot_y0 = ch_y + 18
    plot_y1 = ch_y + ch_h - 38
    plot_w = max(1, plot_x1 - plot_x0)
    plot_h = max(1, plot_y1 - plot_y0)

    max_val = 5.0
    draw.line([(plot_x0, plot_y0), (plot_x0, plot_y1)], fill="#6B7280", width=1)
    draw.line([(plot_x0, plot_y1), (plot_x1, plot_y1)], fill="#6B7280", width=1)

    for step in range(0, 11):
        tick_val = step * 0.5
        tx = int(plot_x0 + (tick_val / max_val) * plot_w)
        draw.line([(tx, plot_y1), (tx, plot_y1 + 4)], fill="#6B7280", width=1)
        t_str = f"{tick_val:.2f}"
        tw, _ = _text_size(draw, t_str, f_lbl)
        draw.text((tx - tw // 2, plot_y1 + 8), t_str, fill=BLACK, font=f_lbl)

    row_step = plot_h / len(series)
    bar_h = max(10, min(16, int(row_step * 0.48)))
    for idx, (lbl, val) in enumerate(series):
        cy_center = plot_y1 - (idx + 0.5) * row_step
        tick_y = int(plot_y1 - (idx + 1) * row_step)
        draw.line([(plot_x0 - 4, tick_y), (plot_x0, tick_y)], fill="#6B7280", width=1)

        lw, lh = _text_size(draw, lbl, f_lbl)
        draw.text((plot_x0 - lw - 10, int(cy_center - lh // 2)), lbl, fill=BLACK, font=f_lbl)

        bw = max(0, int((min(val, max_val) / max_val) * plot_w))
        by0 = int(cy_center - bar_h / 2)
        by1 = int(cy_center + bar_h / 2)
        if bw > 0:
            draw.rectangle((plot_x0, by0, plot_x0 + bw, by1), fill=CHART_BLUE)
        v_str = f"{val:.2f}"
        _, vh = _text_size(draw, v_str, f_val)
        draw.text((plot_x0 + bw + 6, int(cy_center - vh // 2)), v_str, fill=BLACK, font=f_val)

    return ch_y + ch_h


def build_360_report_pages(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
    user_name: str = "",
    month_year: str = "",
    sheet2_info: list[tuple[str, str]] | None = None,
) -> list[Image.Image]:
    """Build Page 1 (Cover) + 12 blank bordered pages with logos, ready for next pages."""
    pages = [_new_report_page()[0] for _ in range(13)]

    # Page 1: Cover Page
    d1 = ImageDraw.Draw(pages[0])
    cx = PAGE_W // 2
    f_cover = _load_font(48, bold=False)
    display_name = user_name.strip() or f"Code: {user_code}"
    display_date = month_year.strip() or datetime.now().strftime("%B %Y")

    _draw_centered_text(d1, cx, 260, "Detailed 360 Degree Feedback", f_cover, fill=BORDER_COLOR)
    _draw_centered_text(d1, cx, 355, "Report", f_cover, fill=BORDER_COLOR)
    _draw_centered_text(d1, cx, 460, "for", f_cover, fill=BORDER_COLOR)
    _draw_centered_text(d1, cx, 565, display_name, f_cover, fill=BORDER_COLOR)
    _draw_centered_text(d1, cx, 1180, display_date, f_cover, fill=BORDER_COLOR)

    # Page 2: Your 360 Degree Results (Sheet 2 Response Rate + Constant Rating Scale)
    d2 = ImageDraw.Draw(pages[1])
    f_h1_red = _load_font(28, bold=True)
    f_sec = _load_font(20, bold=True)
    _draw_centered_text(d2, cx, 185, "Your 360 Degree Results", f_h1_red, fill=BORDER_COLOR, underline=True)

    d2.text((MARGIN, 285), "Response Rate", fill=BLACK, font=f_sec)
    resp_rows = _extract_response_rates(sheet2_info)
    _draw_simple_table(d2, MARGIN, 345, [440, 440], resp_rows, row_height=46, font_size=17, border_width=2)

    d2.text((MARGIN, 650), "Rating Scale Used", fill=BLACK, font=f_sec)
    scale_rows = [
        ["> 0 - 1", "(C) Poor Performance"],
        ["> 1 - 2", "(B) Below Expectations"],
        ["> 2 - 3", "(A) Meets Expectations"],
        ["> 3 - 4", "(A+) Significantly Meets Expectations"],
        ["> 4 - 5", "(E) Exceeds Expectations"],
    ]
    _draw_simple_table(d2, MARGIN, 705, [440, 440], scale_rows, row_height=44, font_size=17, border_width=1)

    # Page 3: 1. Overall Element Wise Scorecard + Bar Graph
    d3 = ImageDraw.Draw(pages[2])
    content_w = PAGE_W - 2 * MARGIN
    d3.text((MARGIN, 185), "1.   Overall Element Wise Scorecard", fill=BLACK, font=f_sec)
    p3_rows = [["Element", "Average Score"]]
    for c in comp_stats:
        v = c.get("total_avg")
        p3_rows.append([c["name"], f"{v:.2f}" if v is not None else "-"])
    tbl_end3 = _draw_simple_table(
        d3, MARGIN, 250, [520, 368], p3_rows, row_height=42, font_size=17, border_width=1, header_rows=1
    )
    _draw_vertical_bar_chart(d3, MARGIN, max(tbl_end3 + 70, 680), content_w, 480, comp_stats)

    # Page 4: 2. Overall Competency Wise Scorecard + Spider Chart
    d4 = ImageDraw.Draw(pages[3])
    d4.text((MARGIN, 185), "2.   Overall Competency Wise Scorecard", fill=BLACK, font=f_sec)
    rater_cols = [name for name, _ in rater_avgs][:5]
    if not rater_cols:
        rater_cols = ["Self", "Reporting Manager", "Manager of Manager", "Peers", "Direct Reportee"]

    p4_rows = [[""] + rater_cols]
    for c in comp_stats:
        r_scores = c.get("rater_scores") or {}
        p4_rows.append(
            [c["name"]]
            + [f"{r_scores[rn]:.2f}" if r_scores.get(rn) is not None else "-" for rn in rater_cols]
        )
    c_w0 = 288
    r_w = (content_w - c_w0) // max(len(rater_cols), 1)
    tbl_end4 = _draw_simple_table(
        d4,
        MARGIN,
        245,
        [c_w0] + [r_w] * len(rater_cols),
        p4_rows,
        row_height=40,
        font_size=14,
        border_width=1,
        header_rows=1,
    )
    _draw_spider_chart_5series(d4, MARGIN - 10, max(tbl_end4 + 55, 650), content_w + 20, 480, comp_stats, rater_cols)

    # Page 5: 3. All Except Self Scorecard – Overall Competency Wise + Horizontal Grouped Bar Chart
    d5 = ImageDraw.Draw(pages[4])
    d5.text((MARGIN, 185), "3.   All Except Self Scorecard \u2013 Overall Competency Wise", fill=BLACK, font=f_sec)
    p5_rows = [["Element", "Self", "All Except Self"]]
    for c in comp_stats:
        sv = c.get("self_avg")
        av = c.get("all_except_self_avg")
        p5_rows.append([
            c["name"],
            f"{sv:.2f}" if sv is not None else "-",
            f"{av:.2f}" if av is not None else "-",
        ])
    tbl_end5 = _draw_simple_table(
        d5, MARGIN, 245, [488, 200, 200], p5_rows, row_height=42, font_size=16, border_width=1, header_rows=1
    )
    _draw_horizontal_grouped_bar_chart(d5, MARGIN - 10, max(tbl_end5 + 95, 640), content_w + 20, 490, comp_stats)

    # Pages 6-8: Detailed Review (2 competencies per page across pages[5], pages[6], pages[7])
    for pg_offset in range(3):
        c_start = pg_offset * 2
        chunk = comp_stats[c_start : c_start + 2]
        if not chunk:
            continue
        dp = ImageDraw.Draw(pages[5 + pg_offset])
        if pg_offset == 0:
            _draw_centered_text(dp, cx, 180, "Detailed Review", f_h1_red, fill=BORDER_COLOR, underline=True)
            cur_y = 240
        else:
            cur_y = 195
        for sub_idx, comp in enumerate(chunk):
            end_y = _draw_single_comp_review_block(dp, MARGIN, cur_y, content_w, c_start + sub_idx + 1, comp)
            cur_y = end_y + 45

    # Page 9: Top Strengths and Development Areas + Analysis of the Above Results
    d9 = ImageDraw.Draw(pages[8])
    d9.text((MARGIN, 185), "Top Strengths and Development Areas", fill=BLACK, font=f_sec)

    p9_cols = [
        ("Areas of Concern\n(0.00 - 1.00)\nC - Poor", "#FF0000", "#FFFFFF"),
        ("Immediate\nDevelopment Area\n(>1.00 - 2.00)\nB - Below", "#FFC000", BLACK),
        ("Development Area\n(>2.00 - 3.00)\nA - Meets", "#FFFF00", BLACK),
        ("Areas of Strength\n(>3.00 - 4.00)\nA+ - Significantly\nMeets", "#92D050", BLACK),
        ("Areas of\nSustainable\nStrength\n(>4.00 - 5.00)\nE - Exceeds", "#00B050", "#FFFFFF"),
    ]
    cw9 = content_w // 5
    col_w9 = [cw9] * 4 + [content_w - 4 * cw9]
    hdr_h9 = 115
    ty9 = 240
    f_hdr9 = _load_font(14, bold=True)
    f_cell9 = _load_font(14, bold=False)

    cx9 = MARGIN
    for ci, (hdr_txt, bg, fg) in enumerate(p9_cols):
        w_c = col_w9[ci]
        draw_rect = (cx9, ty9, cx9 + w_c, ty9 + hdr_h9)
        d9.rectangle(draw_rect, fill=bg, outline="#111827", width=1)
        lines = hdr_txt.split("\n")
        ly = ty9 + 10
        for line in lines:
            lw, _ = _text_size(d9, line, f_hdr9)
            d9.text((cx9 + (w_c - lw) // 2, ly), line, fill=fg, font=f_hdr9)
            ly += 20
        cx9 += w_c
    ty9 += hdr_h9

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

    row_h9 = 64
    strengths_list: list[str] = []
    meets_list: list[str] = []
    dev_list: list[str] = []
    for c in comp_stats:
        score = c.get("total_avg")
        b_idx = _bucket_idx(score)
        cname = c["name"]
        if b_idx >= 3:
            strengths_list.append(f"{cname} ({score:.2f})" if score is not None else cname)
        elif b_idx == 2:
            meets_list.append(f"{cname} ({score:.2f})" if score is not None else cname)
        else:
            dev_list.append(f"{cname} ({score:.2f})" if score is not None else cname)

        cx9 = MARGIN
        for ci in range(5):
            w_c = col_w9[ci]
            d9.rectangle((cx9, ty9, cx9 + w_c, ty9 + row_h9), fill="#FFFFFF", outline="#111827", width=1)
            if ci == b_idx:
                lines = _wrap_text(d9, cname, f_cell9, w_c - 14)
                ly = ty9 + (row_h9 - len(lines) * 20) // 2
                for line in lines:
                    lw, _ = _text_size(d9, line, f_cell9)
                    d9.text((cx9 + (w_c - lw) // 2, ly), line, fill=BLACK, font=f_cell9)
                    ly += 20
            cx9 += w_c
        ty9 += row_h9

    # Analysis of the Above Results
    ay9 = ty9 + 55
    f_an_hdr = _load_font(16, bold=True)
    f_an_body = _load_font(15, bold=False)
    d9.text((MARGIN, ay9), "Analysis of the Above Results:", fill=BLACK, font=f_an_hdr)
    ay9 += 36

    analysis_bullets: list[str] = []
    if strengths_list:
        analysis_bullets.append("Key Strengths (>3.00): " + ", ".join(strengths_list) + ".")
    if meets_list:
        analysis_bullets.append("Meets Expectations (>2.00 - 3.00): " + ", ".join(meets_list) + ".")
    if dev_list:
        analysis_bullets.append("Priority Development / Concern Areas (<=2.00): " + ", ".join(dev_list) + ".")
    if not analysis_bullets:
        analysis_bullets.append("No competency scores available for analysis.")

    # Add notable Self vs All Except Self perception gap if >= 0.75
    gaps = []
    for c in comp_stats:
        sv = c.get("self_avg")
        av = c.get("all_except_self_avg")
        if sv is not None and av is not None and abs(sv - av) >= 0.75:
            direction = "higher than" if sv > av else "lower than"
            gaps.append(f"{c['name']} (Self {sv:.2f} vs. Others {av:.2f}, rated {direction} others)")
    if gaps:
        analysis_bullets.append("Notable Self vs. Others Gaps: " + "; ".join(gaps) + ".")

    for bullet in analysis_bullets:
        lines = _wrap_text(d9, "• " + bullet, f_an_body, content_w)
        for line in lines:
            d9.text((MARGIN + 8, ay9), line, fill=BLACK, font=f_an_body)
            ay9 += 24
        ay9 += 8

    # Pages 10-11: Individual Development Plan (2 boxes on Page 10, 1 box on Page 11 -> 3 total)
    def _draw_idp_box(draw: ImageDraw.ImageDraw, x: int, y: int, w: int) -> int:
        lbl_w = 185
        rows_spec = [
            ("Competence", 44),
            ("Development\nNeed", 170),
            ("How to\nachieve this", 170),
            ("Target Date", 44),
        ]
        f_idp = _load_font(16, bold=True)
        cy = y
        for lbl, rh in rows_spec:
            draw.rectangle((x, cy, x + lbl_w, cy + rh), fill="#FFFFFF", outline="#111827", width=1)
            draw.rectangle((x + lbl_w, cy, x + w, cy + rh), fill="#FFFFFF", outline="#111827", width=1)
            lines = lbl.split("\n")
            ty = cy + (rh - len(lines) * 22) // 2
            for line in lines:
                lw, _ = _text_size(draw, line, f_idp)
                draw.text((x + (lbl_w - lw) // 2, ty), line, fill=BLACK, font=f_idp)
                ty += 22
            cy += rh
        return cy

    d10 = ImageDraw.Draw(pages[9])
    f_sub = _load_font(15, bold=False)
    _draw_centered_text(d10, cx, 185, "Individual Development Plan", f_h1_red, fill=BORDER_COLOR, underline=True)
    d10.text(
        (MARGIN, 245),
        "Detailed competency wise results (listed after this section) provides more details where necessary",
        fill=BLACK,
        font=f_sub,
    )
    box10_1_end = _draw_idp_box(d10, MARGIN, 290, content_w)
    _draw_idp_box(d10, MARGIN, box10_1_end + 50, content_w)

    d11 = ImageDraw.Draw(pages[10])
    _draw_idp_box(d11, MARGIN, 190, content_w)

    # Page 12: Notes
    d12 = ImageDraw.Draw(pages[11])
    f_notes = _load_font(22, bold=False)
    nw, nh = _text_size(d12, "Notes:", f_notes)
    d12.text((MARGIN, 185), "Notes:", fill=BORDER_COLOR, font=f_notes)
    d12.line([(MARGIN, 185 + nh + 4), (MARGIN + nw, 185 + nh + 4)], fill=BORDER_COLOR, width=2)

    # Page 13: Self-Learning Repository
    d13 = ImageDraw.Draw(pages[12])
    _draw_centered_text(d13, cx, 185, "Self-Learning Repository", f_h1_red, fill=BORDER_COLOR, underline=True)
    f_sub = _load_font(16, bold=False)
    sub_txt = "Basis your areas of development please refer to this competency wise self-learning/reading that can be of help."
    sy = 255
    for line in _wrap_text(d13, sub_txt, f_sub, content_w):
        d13.text((MARGIN, sy), line, fill=BLACK, font=f_sub)
        sy += 24
    col_l = 320
    col_r = content_w - col_l
    tbl_hdr_end13 = _draw_simple_table(
        d13,
        MARGIN,
        sy + 20,
        [col_l, col_r],
        [["Competency", "Learning Material"]],
        row_height=44,
        font_size=16,
        border_width=1,
        header_rows=1,
    )
    _draw_simple_table(
        d13,
        MARGIN,
        tbl_hdr_end13,
        [col_l, col_r],
        [["", ""], ["", ""], ["", ""]],
        row_height=185,
        font_size=16,
        border_width=1,
        header_rows=0,
    )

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
    """Render the report and return the PDF as in-memory bytes."""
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
