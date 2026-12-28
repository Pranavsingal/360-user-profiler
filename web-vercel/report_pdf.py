from __future__ import annotations

from datetime import datetime
import io
import math
import os
import textwrap
from PIL import Image, ImageDraw, ImageFont

# A4 portrait at ~150 DPI
PAGE_W = 1240
PAGE_H = 1754
MARGIN = 64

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


def _wrap_text(
    draw: ImageDraw.ImageDraw, text: str, font: ImageFont.FreeTypeFont, max_width: int
) -> list[str]:
    words = text.split()
    if not words:
        return [""]
    lines: list[str] = []
    current = words[0]
    for w in words[1:]:
        test = f"{current} {w}"
        bbox = draw.textbbox((0, 0), test, font=font)
        if bbox[2] - bbox[0] <= max_width:
            current = test
        else:
            lines.append(current)
            current = w
    lines.append(current)
    return lines


def _draw_rounded_rect(
    draw: ImageDraw.ImageDraw,
    xy: tuple[int, int, int, int],
    radius: int,
    fill: str,
    outline: str | None = None,
    width: int = 1,
) -> None:
    draw.rounded_rectangle(xy, radius=radius, fill=fill, outline=outline, width=width)


def _draw_page_footer(
    draw: ImageDraw.ImageDraw, user_code: str, page_num: int, total_pages: int
) -> None:
    f_small = _load_font(16, bold=False)
    y = PAGE_H - 46
    draw.line([(MARGIN, y - 10), (PAGE_W - MARGIN, y - 10)], fill="#cbd5e1", width=1)
    draw.text(
        (MARGIN, y),
        f"360° Degree Feedback Report  |  User Code: {user_code}",
        fill="#64748b",
        font=f_small,
    )
    page_str = f"Page {page_num} of {total_pages}"
    bbox = draw.textbbox((0, 0), page_str, font=f_small)
    draw.text(
        (PAGE_W - MARGIN - (bbox[2] - bbox[0]), y),
        page_str,
        fill="#64748b",
        font=f_small,
    )


def _draw_grouped_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a grouped vertical bar chart comparing Total Avg, Self Avg, and Standard."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(15, bold=False)
    f_lbl_b = _load_font(14, bold=True)
    f_val = _load_font(13, bold=True)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 20, y + 14),
        "Competency Scores vs. Standard Benchmark (Scale 0 - 5)",
        fill="#0f172a",
        font=f_title,
    )

    # Legend
    legend_items = [
        ("User Total Avg", "#2563eb"),
        ("Self Avg", "#f59e0b"),
        ("Standard (All Except Self)", "#64748b"),
    ]
    lx = x + 20
    ly = y + 48
    for label, color in legend_items:
        draw.rectangle((lx, ly + 3, lx + 16, ly + 17), fill=color)
        draw.text((lx + 22, ly), label, fill="#334155", font=f_lbl)
        bbox = draw.textbbox((0, 0), label, font=f_lbl)
        lx += 22 + (bbox[2] - bbox[0]) + 24

    plot_x0 = x + 56
    plot_y0 = y + 84
    plot_x1 = x + w - 24
    plot_y1 = y + h - 68
    plot_h = plot_y1 - plot_y0
    plot_w = plot_x1 - plot_x0

    # Grid lines 0..5
    for val in range(6):
        gy = int(plot_y1 - (val / 5.0) * plot_h)
        draw.line([(plot_x0, gy), (plot_x1, gy)], fill="#e2e8f0", width=1)
        draw.text((plot_x0 - 26, gy - 9), str(val), fill="#64748b", font=f_lbl)

    draw.line([(plot_x0, plot_y0), (plot_x0, plot_y1)], fill="#94a3b8", width=2)
    draw.line([(plot_x0, plot_y1), (plot_x1, plot_y1)], fill="#94a3b8", width=2)

    n = len(comp_stats)
    if n == 0:
        return

    group_w = plot_w / n
    bar_w = min(28, int(group_w * 0.22))
    gap = 4

    for i, item in enumerate(comp_stats):
        cx = int(plot_x0 + group_w * (i + 0.5))
        vals = [
            (item["total_avg"], "#2563eb"),
            (item["self_avg"], "#f59e0b"),
            (item["std_comp"], "#64748b"),
        ]
        total_bars_w = 3 * bar_w + 2 * gap
        start_bx = cx - total_bars_w // 2

        for b_idx, (v, col) in enumerate(vals):
            bx0 = start_bx + b_idx * (bar_w + gap)
            bx1 = bx0 + bar_w
            if v is not None:
                bh = int((min(max(v, 0.0), 5.0) / 5.0) * plot_h)
                by0 = plot_y1 - bh
                draw.rectangle((bx0, by0, bx1, plot_y1), fill=col)
                v_txt = f"{v:.1f}"
                vb = draw.textbbox((0, 0), v_txt, font=f_val)
                draw.text(
                    (bx0 + (bar_w - (vb[2] - vb[0])) // 2, by0 - 17),
                    v_txt,
                    fill="#1e293b",
                    font=f_val,
                )

        # X-axis label wrapped cleanly
        short_name = item["name"]
        lines = textwrap.wrap(short_name, width=16)[:2]
        for l_idx, line in enumerate(lines):
            lb = draw.textbbox((0, 0), line, font=f_lbl_b)
            draw.text(
                (cx - (lb[2] - lb[0]) // 2, plot_y1 + 8 + l_idx * 18),
                line,
                fill="#1e293b",
                font=f_lbl_b,
            )


def _draw_rater_bar_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    rater_avgs: list[tuple[str, float | None]],
) -> None:
    """Draw a horizontal bar chart of average score by rater category."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(15, bold=True)
    f_val = _load_font(15, bold=True)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 20, y + 14),
        "Overall Rating Breakdown by Rater Category",
        fill="#0f172a",
        font=f_title,
    )

    label_w = 168
    bar_x0 = x + 16 + label_w
    bar_x1 = x + w - 66
    bar_max_w = bar_x1 - bar_x0

    row_y = y + 58
    row_h = max(32, (h - 76) // max(len(rater_avgs), 1))

    for r_name, avg in rater_avgs:
        draw.text((x + 16, row_y + 4), r_name, fill="#1e293b", font=f_lbl)
        # Track background
        draw.rounded_rectangle(
            (bar_x0, row_y + 4, bar_x1, row_y + 24), radius=6, fill="#f1f5f9"
        )
        if avg is not None:
            fill_w = int((min(max(avg, 0.0), 5.0) / 5.0) * bar_max_w)
            bar_col = "#0ea5e9" if r_name.lower() != "self" else "#f59e0b"
            if fill_w > 0:
                draw.rounded_rectangle(
                    (bar_x0, row_y + 4, bar_x0 + fill_w, row_y + 24),
                    radius=6,
                    fill=bar_col,
                )
            draw.text((bar_x1 + 12, row_y + 3), f"{avg:.2f}", fill="#0f172a", font=f_val)
        else:
            draw.text((bar_x1 + 12, row_y + 3), "N/A", fill="#94a3b8", font=f_val)
        row_y += row_h


def _draw_radar_chart(
    page_img: Image.Image,
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a 6-axis 360° Radar (Spider) Chart with translucent fills."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(13, bold=True)
    f_ring = _load_font(12, bold=False)
    f_leg = _load_font(13, bold=False)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 18, y + 14),
        "360° Competency Radar Profile",
        fill="#0f172a",
        font=f_title,
    )

    # Legend
    legend = [
        ("User Avg", "#2563eb"),
        ("Self Avg", "#f59e0b"),
        ("Standard", "#64748b"),
    ]
    lx = x + 18
    ly = y + 44
    for lbl, col in legend:
        draw.ellipse((lx, ly + 3, lx + 12, ly + 15), fill=col)
        draw.text((lx + 17, ly), lbl, fill="#334155", font=f_leg)
        bbox = draw.textbbox((0, 0), lbl, font=f_leg)
        lx += 17 + (bbox[2] - bbox[0]) + 18

    n = len(comp_stats)
    if n < 3:
        return

    cx = x + w // 2
    cy = y + h // 2 + 24
    radius = min(w, h) // 2 - 78

    angles = [-math.pi / 2 + (2 * math.pi * i) / n for i in range(n)]

    # Concentric grid rings (1..5)
    for ring in range(1, 6):
        r = radius * (ring / 5.0)
        pts = [
            (cx + r * math.cos(ang), cy + r * math.sin(ang)) for ang in angles
        ]
        draw.polygon(pts, outline="#e2e8f0", width=1)
        draw.text((cx + 4, cy - r - 8), str(ring), fill="#94a3b8", font=f_ring)

    # Axis spokes & labels
    for i, ang in enumerate(angles):
        ex = cx + radius * math.cos(ang)
        ey = cy + radius * math.sin(ang)
        draw.line([(cx, cy), (ex, ey)], fill="#cbd5e1", width=1)

        lx_pos = cx + (radius + 26) * math.cos(ang)
        ly_pos = cy + (radius + 22) * math.sin(ang)
        short = textwrap.wrap(comp_stats[i]["name"], width=15)[:2]
        for l_i, line in enumerate(short):
            lb = draw.textbbox((0, 0), line, font=f_lbl)
            lw = lb[2] - lb[0]
            lh = lb[3] - lb[1]
            tx = lx_pos - lw / 2
            ty = ly_pos - (len(short) * lh) / 2 + l_i * (lh + 2)
            draw.text((tx, ty), line, fill="#1e293b", font=f_lbl)

    def _poly_pts(key: str) -> list[tuple[float, float]]:
        pts = []
        for i, item in enumerate(comp_stats):
            v = item.get(key)
            val = min(max(v, 0.0), 5.0) if v is not None else 0.0
            r = radius * (val / 5.0)
            pts.append((cx + r * math.cos(angles[i]), cy + r * math.sin(angles[i])))
        return pts

    # Translucent fill overlay for User Total Avg & Standard
    overlay = Image.new("RGBA", page_img.size, (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    std_pts = _poly_pts("std_comp")
    user_pts = _poly_pts("total_avg")
    self_pts = _poly_pts("self_avg")

    od.polygon(std_pts, fill=(100, 116, 139, 32))
    od.polygon(user_pts, fill=(37, 99, 235, 58))
    page_img.paste(Image.alpha_composite(page_img.convert("RGBA"), overlay).convert("RGB"))

    # Crisp outlines & vertex dots on top
    series = [
        (std_pts, "#64748b", 2),
        (self_pts, "#f59e0b", 2),
        (user_pts, "#2563eb", 3),
    ]
    for pts, col, width in series:
        draw.polygon(pts, outline=col, width=width)
        for px, py in pts:
            r_dot = 4 if width == 3 else 3
            draw.ellipse((px - r_dot, py - r_dot, px + r_dot, py + r_dot), fill=col)


def _draw_dumbbell_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a Perception Dumbbell Chart comparing Self Avg vs User Total Avg."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(14, bold=True)
    f_val = _load_font(13, bold=True)
    f_leg = _load_font(13, bold=False)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 18, y + 14),
        "Self vs. Others Perception (Dumbbell)",
        fill="#0f172a",
        font=f_title,
    )

    # Legend
    lx = x + 18
    ly = y + 42
    for lbl, col in [("User Total Avg", "#2563eb"), ("Self Avg", "#f59e0b")]:
        draw.ellipse((lx, ly + 3, lx + 11, ly + 14), fill=col)
        draw.text((lx + 16, ly), lbl, fill="#334155", font=f_leg)
        bbox = draw.textbbox((0, 0), lbl, font=f_leg)
        lx += 16 + (bbox[2] - bbox[0]) + 18

    label_w = 205
    px0 = x + 16 + label_w
    px1 = x + w - 26
    pw = px1 - px0

    # Vertical scale gridlines (1..5)
    for val in range(1, 6):
        gx = int(px0 + (val / 5.0) * pw)
        draw.line([(gx, y + 64), (gx, y + h - 24)], fill="#e2e8f0", width=1)
        draw.text((gx - 4, y + h - 22), str(val), fill="#94a3b8", font=f_val)

    row_y = y + 72
    row_h = max(32, (h - 100) // max(len(comp_stats), 1))

    for item in comp_stats:
        short_lbl = textwrap.shorten(item["name"], width=24, placeholder="..")
        draw.text((x + 16, row_y + 4), short_lbl, fill="#1e293b", font=f_lbl)

        t_avg = item["total_avg"]
        s_avg = item["self_avg"]
        cy = row_y + 13
        draw.line([(px0, cy), (px1, cy)], fill="#f1f5f9", width=3)

        if t_avg is not None and s_avg is not None:
            tx = int(px0 + (min(max(t_avg, 0.0), 5.0) / 5.0) * pw)
            sx = int(px0 + (min(max(s_avg, 0.0), 5.0) / 5.0) * pw)
            draw.line([(tx, cy), (sx, cy)], fill="#94a3b8", width=4)
            draw.ellipse((tx - 6, cy - 6, tx + 6, cy + 6), fill="#2563eb")
            draw.ellipse((sx - 6, cy - 6, sx + 6, cy + 6), fill="#f59e0b")

        row_y += row_h


def _draw_gap_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a diverging horizontal bar chart showing Gap vs Standard."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(15, bold=True)
    f_val = _load_font(15, bold=True)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 20, y + 14),
        "Gap vs. Standard Benchmark (User Total Avg - Standard)",
        fill="#0f172a",
        font=f_title,
    )

    label_w = 215
    plot_x0 = x + 16 + label_w
    plot_x1 = x + w - 66
    mid_x = (plot_x0 + plot_x1) // 2
    half_w = (plot_x1 - plot_x0) // 2

    # Scale max diff = 1.5
    max_diff = 1.5
    draw.line([(mid_x, y + 54), (mid_x, y + h - 22)], fill="#475569", width=2)

    row_y = y + 60
    row_h = max(34, (h - 80) // max(len(comp_stats), 1))

    for item in comp_stats:
        short_lbl = textwrap.shorten(item["name"], width=25, placeholder="..")
        draw.text((x + 16, row_y + 4), short_lbl, fill="#1e293b", font=f_lbl)
        t_avg = item["total_avg"]
        s_val = item["std_comp"]
        if t_avg is not None and s_val is not None:
            diff = t_avg - s_val
            clamped = max(-max_diff, min(max_diff, diff))
            bar_len = int((abs(clamped) / max_diff) * half_w)
            if diff >= 0:
                col = "#16a34a"
                draw.rectangle(
                    (mid_x, row_y + 5, mid_x + max(bar_len, 2), row_y + 25), fill=col
                )
                draw.text(
                    (mid_x + bar_len + 8, row_y + 3),
                    f"+{diff:.2f}",
                    fill="#15803d",
                    font=f_val,
                )
            else:
                col = "#dc2626"
                draw.rectangle(
                    (mid_x - max(bar_len, 2), row_y + 5, mid_x, row_y + 25), fill=col
                )
                draw.text(
                    (mid_x - bar_len - 62, row_y + 3),
                    f"{diff:.2f}",
                    fill="#b91c1c",
                    font=f_val,
                )
        row_y += row_h


def _draw_radar_chart(
    page_img: Image.Image,
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a 6-axis 360° Radar (Spider) Chart with translucent fills."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(13, bold=True)
    f_ring = _load_font(12, bold=False)
    f_leg = _load_font(13, bold=False)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 18, y + 14),
        "360° Competency Radar Profile",
        fill="#0f172a",
        font=f_title,
    )

    # Legend
    legend = [
        ("User Avg", "#2563eb"),
        ("Self Avg", "#f59e0b"),
        ("Standard", "#64748b"),
    ]
    lx = x + 18
    ly = y + 44
    for lbl, col in legend:
        draw.ellipse((lx, ly + 3, lx + 12, ly + 15), fill=col)
        draw.text((lx + 17, ly), lbl, fill="#334155", font=f_leg)
        bbox = draw.textbbox((0, 0), lbl, font=f_leg)
        lx += 17 + (bbox[2] - bbox[0]) + 18

    n = len(comp_stats)
    if n < 3:
        return

    cx = x + w // 2
    cy = y + h // 2 + 24
    radius = min(w, h) // 2 - 78

    angles = [-math.pi / 2 + (2 * math.pi * i) / n for i in range(n)]

    # Concentric grid rings (1..5)
    for ring in range(1, 6):
        r = radius * (ring / 5.0)
        pts = [
            (cx + r * math.cos(ang), cy + r * math.sin(ang)) for ang in angles
        ]
        draw.polygon(pts, outline="#e2e8f0", width=1)
        draw.text((cx + 4, cy - r - 8), str(ring), fill="#94a3b8", font=f_ring)

    # Axis spokes & labels
    for i, ang in enumerate(angles):
        ex = cx + radius * math.cos(ang)
        ey = cy + radius * math.sin(ang)
        draw.line([(cx, cy), (ex, ey)], fill="#cbd5e1", width=1)

        lx_pos = cx + (radius + 26) * math.cos(ang)
        ly_pos = cy + (radius + 22) * math.sin(ang)
        short = textwrap.wrap(comp_stats[i]["name"], width=15)[:2]
        for l_i, line in enumerate(short):
            lb = draw.textbbox((0, 0), line, font=f_lbl)
            lw = lb[2] - lb[0]
            lh = lb[3] - lb[1]
            tx = lx_pos - lw / 2
            ty = ly_pos - (len(short) * lh) / 2 + l_i * (lh + 2)
            draw.text((tx, ty), line, fill="#1e293b", font=f_lbl)

    def _poly_pts(key: str) -> list[tuple[float, float]]:
        pts = []
        for i, item in enumerate(comp_stats):
            v = item.get(key)
            val = min(max(v, 0.0), 5.0) if v is not None else 0.0
            r = radius * (val / 5.0)
            pts.append((cx + r * math.cos(angles[i]), cy + r * math.sin(angles[i])))
        return pts

    # Translucent fill overlay for User Total Avg & Standard
    overlay = Image.new("RGBA", page_img.size, (0, 0, 0, 0))
    od = ImageDraw.Draw(overlay)
    std_pts = _poly_pts("std_comp")
    user_pts = _poly_pts("total_avg")
    self_pts = _poly_pts("self_avg")

    od.polygon(std_pts, fill=(100, 116, 139, 32))
    od.polygon(user_pts, fill=(37, 99, 235, 58))
    page_img.paste(Image.alpha_composite(page_img.convert("RGBA"), overlay).convert("RGB"))

    # Crisp outlines & vertex dots on top
    series = [
        (std_pts, "#64748b", 2),
        (self_pts, "#f59e0b", 2),
        (user_pts, "#2563eb", 3),
    ]
    for pts, col, width in series:
        draw.polygon(pts, outline=col, width=width)
        for px, py in pts:
            r_dot = 4 if width == 3 else 3
            draw.ellipse((px - r_dot, py - r_dot, px + r_dot, py + r_dot), fill=col)


def _draw_dumbbell_chart(
    draw: ImageDraw.ImageDraw,
    x: int,
    y: int,
    w: int,
    h: int,
    comp_stats: list[dict],
) -> None:
    """Draw a Perception Dumbbell Chart comparing Self Avg vs User Total Avg."""
    f_title = _load_font(20, bold=True)
    f_lbl = _load_font(14, bold=True)
    f_val = _load_font(13, bold=True)
    f_leg = _load_font(13, bold=False)

    _draw_rounded_rect(draw, (x, y, x + w, y + h), 10, fill="#ffffff", outline="#cbd5e1")
    draw.text(
        (x + 18, y + 14),
        "Self vs. Others Perception (Dumbbell)",
        fill="#0f172a",
        font=f_title,
    )

    # Legend
    lx = x + 18
    ly = y + 42
    for lbl, col in [("User Total Avg", "#2563eb"), ("Self Avg", "#f59e0b")]:
        draw.ellipse((lx, ly + 3, lx + 11, ly + 14), fill=col)
        draw.text((lx + 16, ly), lbl, fill="#334155", font=f_leg)
        bbox = draw.textbbox((0, 0), lbl, font=f_leg)
        lx += 16 + (bbox[2] - bbox[0]) + 18

    label_w = 205
    px0 = x + 16 + label_w
    px1 = x + w - 26
    pw = px1 - px0

    # Vertical scale gridlines (1..5)
    for val in range(1, 6):
        gx = int(px0 + (val / 5.0) * pw)
        draw.line([(gx, y + 64), (gx, y + h - 24)], fill="#e2e8f0", width=1)
        draw.text((gx - 4, y + h - 22), str(val), fill="#94a3b8", font=f_val)

    row_y = y + 72
    row_h = max(32, (h - 100) // max(len(comp_stats), 1))

    for item in comp_stats:
        short_lbl = textwrap.shorten(item["name"], width=24, placeholder="..")
        draw.text((x + 16, row_y + 4), short_lbl, fill="#1e293b", font=f_lbl)

        t_avg = item["total_avg"]
        s_avg = item["self_avg"]
        cy = row_y + 13
        draw.line([(px0, cy), (px1, cy)], fill="#f1f5f9", width=3)

        if t_avg is not None and s_avg is not None:
            tx = int(px0 + (min(max(t_avg, 0.0), 5.0) / 5.0) * pw)
            sx = int(px0 + (min(max(s_avg, 0.0), 5.0) / 5.0) * pw)
            draw.line([(tx, cy), (sx, cy)], fill="#94a3b8", width=4)
            draw.ellipse((tx - 6, cy - 6, tx + 6, cy + 6), fill="#2563eb")
            draw.ellipse((sx - 6, cy - 6, sx + 6, cy + 6), fill="#f59e0b")

        row_y += row_h


def build_360_report_pages(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
) -> list[Image.Image]:
    """Build multi-page 360° report images (Page 1: Overview & Charts, Page 2: Details, Page 3: Improvement Plan)."""
    f_h1 = _load_font(34, bold=True)
    f_h2 = _load_font(22, bold=True)
    f_sub = _load_font(18, bold=False)
    f_kpi_lbl = _load_font(15, bold=True)
    f_kpi_val = _load_font(28, bold=True)
    f_tbl_h = _load_font(15, bold=True)
    f_tbl = _load_font(15, bold=False)
    f_tbl_b = _load_font(15, bold=True)
    f_body = _load_font(16, bold=False)
    f_body_b = _load_font(16, bold=True)

    content_w = PAGE_W - 2 * MARGIN
    date_str = datetime.now().strftime("%d %b %Y")

    # Compute overall KPIs
    valid_totals = [c["total_avg"] for c in comp_stats if c["total_avg"] is not None]
    valid_selfs = [c["self_avg"] for c in comp_stats if c["self_avg"] is not None]
    valid_stds = [c["std_comp"] for c in comp_stats if c["std_comp"] is not None]

    overall_total = sum(valid_totals) / len(valid_totals) if valid_totals else None
    overall_self = sum(valid_selfs) / len(valid_selfs) if valid_selfs else None
    overall_std = sum(valid_stds) / len(valid_stds) if valid_stds else None
    above_count = sum(
        1
        for c in comp_stats
        if c["total_avg"] is not None
        and c["std_comp"] is not None
        and c["total_avg"] >= c["std_comp"]
    )

    # ==================== PAGE 1: EXECUTIVE SUMMARY & VISUAL GRAPHICS ====================
    p1 = Image.new("RGB", (PAGE_W, PAGE_H), "#f8fafc")
    d1 = ImageDraw.Draw(p1)

    # Header Banner
    d1.rectangle((0, 0, PAGE_W, 148), fill="#0f172a")
    d1.text((MARGIN, 34), "360° DEGREE FEEDBACK REPORT", fill="#ffffff", font=f_h1)
    d1.text(
        (MARGIN, 84),
        f"Participant Code: {user_code}   |   Generated: {date_str}",
        fill="#cbd5e1",
        font=f_sub,
    )

    # KPI Cards Row
    kpi_y = 162
    kpi_h = 86
    kpi_gap = 16
    kpi_w = (content_w - 3 * kpi_gap) // 4
    kpis = [
        (
            "Overall Competency Avg",
            f"{overall_total:.2f}" if overall_total is not None else "-",
            "#1d4ed8",
        ),
        (
            "Standard Benchmark Avg",
            f"{overall_std:.2f}" if overall_std is not None else "-",
            "#334155",
        ),
        (
            "Overall Self Avg",
            f"{overall_self:.2f}" if overall_self is not None else "-",
            "#d97706",
        ),
        (
            "Competencies >= Std",
            f"{above_count} / {len(comp_stats)}",
            "#15803d" if above_count >= len(comp_stats) / 2 else "#b91c1c",
        ),
    ]
    for i, (klbl, kval, kcol) in enumerate(kpis):
        kx = MARGIN + i * (kpi_w + kpi_gap)
        _draw_rounded_rect(
            d1, (kx, kpi_y, kx + kpi_w, kpi_y + kpi_h), 10, fill="#ffffff", outline="#cbd5e1"
        )
        d1.text((kx + 16, kpi_y + 12), klbl, fill="#64748b", font=f_kpi_lbl)
        d1.text((kx + 16, kpi_y + 38), kval, fill=kcol, font=f_kpi_val)

    # Side-by-Side Row: Radar Chart (Left) + Rater Breakdown (Right)
    half_w = (content_w - 20) // 2
    _draw_radar_chart(p1, d1, MARGIN, 266, half_w, 396, comp_stats)
    _draw_rater_bar_chart(d1, MARGIN + half_w + 20, 266, half_w, 396, rater_avgs)

    # Visual Graphic 3: Grouped Bar Chart
    _draw_grouped_bar_chart(d1, MARGIN, 680, content_w, 370, comp_stats)

    # Competency Summary Table
    tbl_y = 1068
    _draw_rounded_rect(
        d1, (MARGIN, tbl_y, PAGE_W - MARGIN, tbl_y + 390), 10, fill="#ffffff", outline="#cbd5e1"
    )
    d1.text((MARGIN + 20, tbl_y + 14), "Competency Score Summary", fill="#0f172a", font=f_h2)

    cols = [
        ("Competency", 370),
        ("Self Avg", 120),
        ("Total Avg", 120),
        ("Standard", 120),
        ("Gap (Diff)", 140),
        ("Status", 200),
    ]
    hy = tbl_y + 56
    d1.rectangle((MARGIN + 16, hy, PAGE_W - MARGIN - 16, hy + 36), fill="#0f172a")
    cx = MARGIN + 24
    for cname, cw in cols:
        d1.text((cx, hy + 8), cname, fill="#ffffff", font=f_tbl_h)
        cx += cw

    ry = hy + 40
    for idx, item in enumerate(comp_stats):
        bg = "#ffffff" if idx % 2 == 0 else "#f8fafc"
        d1.rectangle((MARGIN + 16, ry, PAGE_W - MARGIN - 16, ry + 42), fill=bg)
        t_val = item["total_avg"]
        s_val = item["self_avg"]
        std_val = item["std_comp"]
        diff = (t_val - std_val) if (t_val is not None and std_val is not None) else None

        status = "-"
        st_col = "#64748b"
        if diff is not None:
            if diff > 0.005:
                status = "Above Standard"
                st_col = "#15803d"
            elif diff < -0.005:
                status = "Needs Improvement"
                st_col = "#b91c1c"
            else:
                status = "On Par"
                st_col = "#1d4ed8"

        row_vals = [
            (item["name"], "#0f172a", f_tbl_b),
            (f"{s_val:.2f}" if s_val is not None else "-", "#1e293b", f_tbl),
            (f"{t_val:.2f}" if t_val is not None else "-", "#1e293b", f_tbl_b),
            (f"{std_val:.1f}" if std_val is not None else "-", "#475569", f_tbl),
            (
                f"{diff:+.2f}" if diff is not None else "-",
                st_col,
                f_tbl_b,
            ),
            (status, st_col, f_tbl_b),
        ]
        cx = MARGIN + 24
        for (txt, col, fnt), (_, cw) in zip(row_vals, cols):
            d1.text((cx, ry + 11), txt, fill=col, font=fnt)
            cx += cw
        ry += 44

    # ==================== PAGE 2: GAP CHART & STATEMENT DETAILS ====================
    p2 = Image.new("RGB", (PAGE_W, PAGE_H), "#f8fafc")
    d2 = ImageDraw.Draw(p2)

    d2.rectangle((0, 0, PAGE_W, 106), fill="#0f172a")
    d2.text(
        (MARGIN, 28),
        f"DETAILED STATEMENT ANALYSIS  —  Code: {user_code}",
        fill="#ffffff",
        font=f_h2,
    )
    d2.text(
        (MARGIN, 62),
        "Gap-to-Standard Visual & Statement-by-Statement Comparison",
        fill="#cbd5e1",
        font=f_sub,
    )

    half_w2 = (content_w - 20) // 2
    _draw_gap_chart(d2, MARGIN, 126, half_w2, 326, comp_stats)
    _draw_dumbbell_chart(d2, MARGIN + half_w2 + 20, 126, half_w2, 326, comp_stats)

    has_statements = any(c.get("statements") for c in comp_stats)

    # Page 2 Details Table
    st_y = 472
    if has_statements:
        d2.text((MARGIN, st_y), "Statement-Level Scores vs. Standard Benchmark", fill="#0f172a", font=f_h2)
        cy = st_y + 38

        for item in comp_stats:
            if cy > PAGE_H - 180:
                break
            hdr_bg = item["color"]
            d2.rectangle((MARGIN, cy, PAGE_W - MARGIN, cy + 32), fill=hdr_bg)
            d2.text((MARGIN + 12, cy + 6), item["name"], fill="#0f172a", font=f_tbl_b)
            d2.text((MARGIN + 640, cy + 6), "Self", fill="#334155", font=f_tbl_b)
            d2.text((MARGIN + 730, cy + 6), "Stmt Avg", fill="#334155", font=f_tbl_b)
            d2.text((MARGIN + 850, cy + 6), "Standard", fill="#334155", font=f_tbl_b)
            d2.text((MARGIN + 970, cy + 6), "Diff", fill="#334155", font=f_tbl_b)
            cy += 34

            for st in item["statements"]:
                lines = _wrap_text(d2, st["text"], f_tbl, 595)[:2]
                row_h = max(30, 10 + len(lines) * 20)
                d2.rectangle(
                    (MARGIN, cy, PAGE_W - MARGIN, cy + row_h),
                    fill="#ffffff",
                    outline="#e2e8f0",
                )
                for l_i, line in enumerate(lines):
                    d2.text((MARGIN + 12, cy + 5 + l_i * 20), line, fill="#1e293b", font=f_tbl)

                self_t = f"{st['self']:.1f}" if st["self"] is not None else "-"
                avg_t = f"{st['avg']:.2f}" if st["avg"] is not None else "-"
                std_t = f"{st['std']:.1f}" if st["std"] is not None else "-"
                diff_v = (
                    (st["avg"] - st["std"])
                    if (st["avg"] is not None and st["std"] is not None)
                    else None
                )
                diff_t = f"{diff_v:+.2f}" if diff_v is not None else "-"
                d_col = (
                    "#15803d"
                    if (diff_v is not None and diff_v >= 0)
                    else ("#b91c1c" if diff_v is not None else "#64748b")
                )

                d2.text((MARGIN + 645, cy + 7), self_t, fill="#1e293b", font=f_tbl)
                d2.text((MARGIN + 740, cy + 7), avg_t, fill="#0369a1", font=f_tbl_b)
                d2.text((MARGIN + 865, cy + 7), std_t, fill="#475569", font=f_tbl)
                d2.text((MARGIN + 970, cy + 7), diff_t, fill=d_col, font=f_tbl_b)
                cy += row_h
            cy += 8
    else:
        d2.text((MARGIN, st_y), "Combined Competency & Rater Score Matrix", fill="#0f172a", font=f_h2)
        cy = st_y + 40
        rater_names = [r_name for r_name, _ in rater_avgs[:6]]
        comp_col_w = 270
        other_cols = len(rater_names) + 3  # raters + Avg + Std + Diff
        num_col_w = max(72, (content_w - comp_col_w) // max(other_cols, 1))

        d2.rectangle((MARGIN, cy, PAGE_W - MARGIN, cy + 40), fill="#0f172a")
        d2.text((MARGIN + 10, cy + 10), "Competency", fill="#ffffff", font=f_tbl_b)
        cx = MARGIN + comp_col_w
        for rn in rater_names:
            short_rn = textwrap.shorten(rn, width=10, placeholder=".")
            d2.text((cx, cy + 10), short_rn, fill="#ffffff", font=f_tbl_b)
            cx += num_col_w
        for lbl in ("Avg", "Std", "Diff"):
            d2.text((cx, cy + 10), lbl, fill="#ffffff", font=f_tbl_b)
            cx += num_col_w
        cy += 42

        for idx, item in enumerate(comp_stats):
            bg = "#ffffff" if idx % 2 == 0 else "#f8fafc"
            d2.rectangle((MARGIN, cy, PAGE_W - MARGIN, cy + 44), fill=bg, outline="#e2e8f0")
            d2.text((MARGIN + 10, cy + 12), textwrap.shorten(item["name"], width=30, placeholder=".."), fill="#0f172a", font=f_tbl_b)
            cx = MARGIN + comp_col_w
            r_scores = item.get("rater_scores") or {}
            for rn in rater_names:
                rv = r_scores.get(rn)
                d2.text((cx + 8, cy + 12), f"{rv:.1f}" if rv is not None else "-", fill="#1e293b", font=f_tbl)
                cx += num_col_w
            t_v = item["total_avg"]
            s_v = item["std_comp"]
            diff_v = (t_v - s_v) if (t_v is not None and s_v is not None) else None
            d_col = "#15803d" if (diff_v is not None and diff_v >= 0) else ("#b91c1c" if diff_v is not None else "#64748b")
            d2.text((cx + 4, cy + 12), f"{t_v:.2f}" if t_v is not None else "-", fill="#0369a1", font=f_tbl_b)
            cx += num_col_w
            d2.text((cx + 4, cy + 12), f"{s_v:.1f}" if s_v is not None else "-", fill="#475569", font=f_tbl)
            cx += num_col_w
            d2.text((cx + 4, cy + 12), f"{diff_v:+.2f}" if diff_v is not None else "-", fill=d_col, font=f_tbl_b)
            cy += 46

    # ==================== PAGE 3: AREAS FOR IMPROVEMENT (DEDICATED PAGE) ====================
    p3 = Image.new("RGB", (PAGE_W, PAGE_H), "#f8fafc")
    d3 = ImageDraw.Draw(p3)

    d3.rectangle((0, 0, PAGE_W, 120), fill="#991b1b")
    d3.text(
        (MARGIN, 28),
        "AREAS WHERE IMPROVEMENT IS NEEDED",
        fill="#ffffff",
        font=f_h1,
    )
    d3.text(
        (MARGIN, 74),
        f"Participant Code: {user_code}   |   Prioritized by Gap Below Standard Benchmark",
        fill="#fecaca",
        font=f_sub,
    )

    iy = 144

    # Section 1: Competencies Below Standard
    below_comps = [
        c
        for c in comp_stats
        if c["total_avg"] is not None
        and c["std_comp"] is not None
        and c["total_avg"] < c["std_comp"]
    ]
    below_comps.sort(key=lambda c: c["total_avg"] - c["std_comp"])

    d3.text(
        (MARGIN, iy),
        f"1. Competencies Below Standard ({len(below_comps)} identified)",
        fill="#0f172a",
        font=f_h2,
    )
    iy += 36

    if not below_comps:
        _draw_rounded_rect(
            d3, (MARGIN, iy, PAGE_W - MARGIN, iy + 56), 8, fill="#dcfce7", outline="#86efac"
        )
        d3.text(
            (MARGIN + 18, iy + 16),
            "All competencies meet or exceed the standard benchmark!",
            fill="#15803d",
            font=f_body_b,
        )
        iy += 76
    else:
        for c in below_comps:
            gap = c["total_avg"] - c["std_comp"]
            self_gap_note = ""
            if c["self_avg"] is not None and c["self_avg"] - c["total_avg"] >= 0.4:
                self_gap_note = (
                    f"  |  Perception Gap: Self ({c['self_avg']:.2f}) is higher than "
                    f"overall rating ({c['total_avg']:.2f})"
                )
            box_h = 68
            _draw_rounded_rect(
                d3, (MARGIN, iy, PAGE_W - MARGIN, iy + box_h), 8, fill="#ffffff", outline="#fca5a5"
            )
            d3.rectangle((MARGIN, iy, MARGIN + 8, iy + box_h), fill="#dc2626")
            d3.text((MARGIN + 22, iy + 10), c["name"], fill="#991b1b", font=f_body_b)
            d3.text(
                (MARGIN + 22, iy + 36),
                f"Actual Avg: {c['total_avg']:.2f}   |   Standard: {c['std_comp']:.1f}   |   "
                f"Gap: {gap:.2f}{self_gap_note}",
                fill="#334155",
                font=f_body,
            )
            iy += box_h + 10

    iy += 14

    # Section 2: Specific Statements Below Standard (or Lowest Raters when no statements)
    if has_statements:
        below_stmts = []
        for c in comp_stats:
            for st in c["statements"]:
                if st["avg"] is not None and st["std"] is not None and st["avg"] < st["std"]:
                    below_stmts.append(
                        {
                            "comp": c["name"],
                            "text": st["text"],
                            "avg": st["avg"],
                            "std": st["std"],
                            "gap": st["avg"] - st["std"],
                            "lowest_rater": st.get("lowest_rater", ""),
                        }
                    )
        below_stmts.sort(key=lambda s: s["gap"])

        d3.text(
            (MARGIN, iy),
            f"2. Priority Statements Requiring Focus (Top {min(len(below_stmts), 8)} of {len(below_stmts)})",
            fill="#0f172a",
            font=f_h2,
        )
        iy += 36

        if not below_stmts:
            _draw_rounded_rect(
                d3, (MARGIN, iy, PAGE_W - MARGIN, iy + 56), 8, fill="#dcfce7", outline="#86efac"
            )
            d3.text(
                (MARGIN + 18, iy + 16),
                "No individual statements fell below the standard benchmark.",
                fill="#15803d",
                font=f_body_b,
            )
            iy += 76
        else:
            for idx, st in enumerate(below_stmts[:8], start=1):
                if iy > PAGE_H - 220:
                    break
                wrapped = _wrap_text(d3, st["text"], f_body, content_w - 44)[:2]
                box_h = 46 + len(wrapped) * 22
                _draw_rounded_rect(
                    d3, (MARGIN, iy, PAGE_W - MARGIN, iy + box_h), 8, fill="#ffffff", outline="#cbd5e1"
                )
                hdr_line = (
                    f"{idx}. [{st['comp']}]   Avg: {st['avg']:.2f} vs Std: {st['std']:.1f}   "
                    f"(Gap: {st['gap']:.2f})"
                )
                if st["lowest_rater"]:
                    hdr_line += f"   |   Lowest Rater: {st['lowest_rater']}"
                d3.text((MARGIN + 16, iy + 8), hdr_line, fill="#b91c1c", font=f_tbl_b)
                for l_i, line in enumerate(wrapped):
                    d3.text((MARGIN + 16, iy + 34 + l_i * 22), line, fill="#1e293b", font=f_body)
                iy += box_h + 10
    else:
        d3.text(
            (MARGIN, iy),
            "2. Lowest Rater & Competency Breakdown",
            fill="#0f172a",
            font=f_h2,
        )
        iy += 36
        for idx, c in enumerate(comp_stats, start=1):
            if iy > PAGE_H - 200:
                break
            box_h = 54
            _draw_rounded_rect(
                d3, (MARGIN, iy, PAGE_W - MARGIN, iy + box_h), 8, fill="#ffffff", outline="#cbd5e1"
            )
            avg_s = f"{c['total_avg']:.2f}" if c["total_avg"] is not None else "-"
            std_s = f"{c['std_comp']:.1f}" if c["std_comp"] is not None else "-"
            low_s = c.get("lowest_rater") or "-"
            line = f"{idx}. {c['name']}   |   Avg: {avg_s} vs Std: {std_s}   |   Lowest Rater: {low_s}"
            d3.text((MARGIN + 16, iy + 16), line, fill="#1e293b", font=f_body)
            iy += box_h + 8

    # Section 3: Strengths Callout (Above Standard)
    above_comps = [
        c
        for c in comp_stats
        if c["total_avg"] is not None
        and c["std_comp"] is not None
        and c["total_avg"] >= c["std_comp"]
    ]
    if iy < PAGE_H - 150:
        iy += 8
        d3.text((MARGIN, iy), "3. Key Strengths (At or Above Standard)", fill="#0f172a", font=f_h2)
        iy += 34
        if above_comps:
            txt = "  |  ".join(
                f"{c['name']}: {c['total_avg']:.2f} (Std {c['std_comp']:.1f}, +{c['total_avg'] - c['std_comp']:.2f})"
                for c in above_comps
            )
        else:
            txt = "Focus on lifting core competencies above standard benchmarks."
        wrapped_s = _wrap_text(d3, txt, f_body, content_w - 32)[:2]
        sh = 24 + len(wrapped_s) * 22
        _draw_rounded_rect(
            d3, (MARGIN, iy, PAGE_W - MARGIN, iy + sh), 8, fill="#dcfce7", outline="#86efac"
        )
        for l_i, line in enumerate(wrapped_s):
            d3.text((MARGIN + 16, iy + 12 + l_i * 22), line, fill="#14532d", font=f_body_b)

    pages = [p1, p2, p3]
    for idx, page in enumerate(pages, start=1):
        _draw_page_footer(ImageDraw.Draw(page), user_code, idx, len(pages))

    return pages


def save_360_report_pdf(pages: list[Image.Image], output_path: str) -> None:
    """Save rendered report pages into a single multi-page PDF."""
    if not pages:
        raise ValueError("No report pages to save.")
    rgb_pages = [p.convert("RGB") for p in pages]
    rgb_pages[0].save(
        output_path,
        "PDF",
        resolution=150.0,
        save_all=True,
        append_images=rgb_pages[1:],
    )


def render_360_report_pdf_bytes(
    user_code: str,
    comp_stats: list[dict],
    rater_avgs: list[tuple[str, float | None]],
) -> bytes:
    """Render the 360-degree report and return the PDF as in-memory bytes."""
    pages = build_360_report_pages(user_code, comp_stats, rater_avgs)
    if not pages:
        raise ValueError("No report pages to save.")
    rgb_pages = [p.convert("RGB") for p in pages]
    buf = io.BytesIO()
    rgb_pages[0].save(
        buf,
        "PDF",
        resolution=150.0,
        save_all=True,
        append_images=rgb_pages[1:],
    )
    return buf.getvalue()
