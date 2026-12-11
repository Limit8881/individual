# -*- coding: utf-8 -*-
"""
Single-pass generator for EdUHK INT6064 Individual Teaching Module:
"Can Our Retention Tank Handle a Black Rainstorm? Modelling Stormwater Drainage in Hong Kong"

Generates all 9 deliverables strictly inside:
c:\\Users\\刘逸飞\\Desktop\\周三个人作业\\新个人作业_独立版本\\
"""

import base64
import io
import json
import math
import os
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Inches, Pt, RGBColor
from pptx import Presentation
from pptx.dml.color import RGBColor as PptRGB
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptInches, Pt as PptPt

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
BASE_DIR = Path(r"c:\Users\刘逸飞\Desktop\周三个人作业\新个人作业_独立版本")
ARTIFACT_DIR = BASE_DIR / "1_Artifact"
SLIDES_DIR = BASE_DIR / "2_Slides"
VIDEO_DIR = BASE_DIR / "3_Video"
BUILD_DIR = BASE_DIR / "_build"
CHART_DIR = BUILD_DIR / "charts"

for d in (ARTIFACT_DIR, SLIDES_DIR, VIDEO_DIR, BUILD_DIR, CHART_DIR):
    d.mkdir(parents=True, exist_ok=True)

# ---------------------------------------------------------------------------
# Physical & Simulation Model (single source of truth)
# ---------------------------------------------------------------------------
A_CATCH = 1200.0   # Campus roof & courtyard catchment area (m^2)
A_TANK = 80.0      # Retention tank base area (m^2)
H_MAX = 3.0        # Safe overflow threshold (m)
C_RUNOFF = 11.0    # Upstream hillside/roadway runoff concentration multiplier
H0 = 0.15          # Initial water depth in tank (m)
DT = 1.0           # Time step (min)


def rainfall_intensity(t: int) -> float:
    """Piecewise Hong Kong Black Rainstorm rainfall intensity I(t) in mm/hr."""
    if t < 15:
        return 5.0
    elif t < 30:
        return 90.0
    elif t < 45:
        return 15.0
    else:
        return 0.0


def update_depth_buggy(h: float, rain_mm_hr: float) -> float:
    """Buggy Starter model: constant outflow=0.04 m/min and no non-negative guard."""
    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT
    outflow = 0.04 * DT
    return h + dh_in - outflow


def update_depth_solution(h: float, rain_mm_hr: float, k: float = 0.04) -> float:
    """Fixed Solution model: Torricelli's Law outflow = k * sqrt(h) and max(0.0, ...)."""
    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT
    outflow = k * math.sqrt(max(h, 0.0)) * DT
    return max(0.0, h + dh_in - outflow)


def simulate(mode: str = "solution", k: float = 0.04, total_min: int = 120):
    ts = list(range(total_min + 1))
    hs = [H0]
    h = H0
    for t in range(total_min):
        rain = rainfall_intensity(t)
        if mode == "buggy":
            h = update_depth_buggy(h, rain)
        else:
            h = update_depth_solution(h, rain, k=k)
        hs.append(h)
    return ts, hs


# Compute reference curves
TS_120, HS_BUGGY = simulate("buggy", total_min=120)
_, HS_K04 = simulate("solution", k=0.04, total_min=120)
_, HS_K06 = simulate("solution", k=0.06, total_min=120)

CALIBRATION_KS = [0.03, 0.04, 0.05, 0.06, 0.07]
CALIBRATION_ROWS = []
for kv in CALIBRATION_KS:
    _, curve = simulate("solution", k=kv, total_min=120)
    peak60 = max(curve[:61])
    t_peak = curve[:61].index(peak60)
    CALIBRATION_ROWS.append({
        "k": kv,
        "peak": peak60,
        "t_peak": t_peak,
        "overflow": peak60 > H_MAX,
        "h60": curve[60],
        "h120": curve[120],
        "curve": curve,
    })

# ---------------------------------------------------------------------------
# High-DPI Chart Generation via Pillow
# ---------------------------------------------------------------------------
def get_font(size: int, bold: bool = False):
    candidates = (
        [
            r"C:\Windows\Fonts\arialbd.ttf",
            r"C:\Windows\Fonts\segoeuib.ttf",
            r"C:\Windows\Fonts\calibrib.ttf",
        ]
        if bold
        else [
            r"C:\Windows\Fonts\arial.ttf",
            r"C:\Windows\Fonts\segoeui.ttf",
            r"C:\Windows\Fonts\calibri.ttf",
        ]
    )
    for p in candidates:
        if os.path.exists(p):
            try:
                return ImageFont.truetype(p, size)
            except Exception:
                pass
    return ImageFont.load_default()


def draw_dashed_line(draw, x1, y1, x2, y2, fill, width=3, dash=14, gap=10):
    dx = x2 - x1
    dy = y2 - y1
    length = math.hypot(dx, dy)
    if length == 0:
        return
    ux, uy = dx / length, dy / length
    pos = 0.0
    while pos < length:
        end = min(pos + dash, length)
        draw.line(
            [(x1 + ux * pos, y1 + uy * pos), (x1 + ux * end, y1 + uy * end)],
            fill=fill,
            width=width,
        )
        pos += dash + gap


def generate_comparison_chart(out_path: Path):
    """Creates a clean dual-panel 1600x820 chart comparing Buggy vs Solution (k=0.04, k=0.06)."""
    W, H = 1600, 820
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_title = get_font(30, bold=True)
    f_sub = get_font(20, bold=True)
    f_axis = get_font(18, bold=False)
    f_label = get_font(17, bold=True)
    f_note = get_font(16, bold=False)

    draw.text(
        (60, 22),
        "Hong Kong Black Rainstorm Retention Tank Simulation: Buggy vs. Torricelli Solution",
        fill=(15, 35, 66),
        font=f_title,
    )
    draw.text(
        (60, 62),
        "A_catch = 1200 m2 | A_tank = 80 m2 | C_runoff = 11.0 | Safe Limit H_max = 3.0 m | dt = 1 min",
        fill=(80, 95, 115),
        font=f_axis,
    )

    panels = [
        {
            "title": "(a) 60-Min Black Rainstorm (Peak Overflow Distortion)",
            "box": (95, 120, 775, 670),
            "t_max": 60,
            "y_min": -0.5,
            "y_max": 3.5,
            "x_ticks": [0, 15, 30, 45, 60],
            "y_ticks": [-0.5, 0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5],
        },
        {
            "title": "(b) Extended 120-Min Drainage (Post-Storm Negative Depth Bug)",
            "box": (895, 120, 1555, 670),
            "t_max": 120,
            "y_min": -0.5,
            "y_max": 3.5,
            "x_ticks": [0, 30, 45, 60, 90, 120],
            "y_ticks": [-0.5, 0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5],
        },
    ]

    for p in panels:
        x0, y0, x1, y1 = p["box"]
        t_max = p["t_max"]
        ymin, ymax = p["y_min"], p["y_max"]

        def map_x(t):
            return x0 + (t / t_max) * (x1 - x0)

        def map_y(val):
            return y1 - ((val - ymin) / (ymax - ymin)) * (y1 - y0)

        # Peak rain shading 15..30 min
        draw.rectangle([map_x(15), y0, map_x(30), y1], fill=(235, 244, 255))
        draw.text((map_x(15.5), y0 + 8), "Peak 90 mm/hr", fill=(45, 95, 160), font=f_note)

        # Negative impossible zone shading y < 0
        y_zero = map_y(0.0)
        draw.rectangle([x0, y_zero, x1, y1], fill=(255, 238, 238))

        # Gridlines
        for yt in p["y_ticks"]:
            yy = map_y(yt)
            draw.line([(x0, yy), (x1, yy)], fill=(225, 230, 238), width=1)
            draw.text((x0 - 52, yy - 10), f"{yt:+.1f}" if yt < 0 else f"{yt:.1f}", fill=(60, 70, 85), font=f_axis)

        for xt in p["x_ticks"]:
            xx = map_x(xt)
            draw.line([(xx, y0), (xx, y1)], fill=(225, 230, 238), width=1)
            draw.text((xx - 12, y1 + 10), str(xt), fill=(60, 70, 85), font=f_axis)

        # Axes border
        draw.rectangle([x0, y0, x1, y1], outline=(50, 65, 85), width=2)
        draw.text((x0, y0 - 30), p["title"], fill=(15, 35, 66), font=f_sub)
        draw.text(((x0 + x1) / 2 - 55, y1 + 38), "Time t (min)", fill=(40, 50, 65), font=f_axis)

        # Threshold lines: H_max = 3.0 m and h = 0.0 m
        y_hmax = map_y(H_MAX)
        draw_dashed_line(draw, x0, y_hmax, x1, y_hmax, fill=(200, 35, 45), width=3)
        draw.text((x0 + 8, y_hmax - 24), "Safe Limit H_max = 3.0 m", fill=(190, 25, 35), font=f_label)
        draw.line([(x0, y_zero), (x1, y_zero)], fill=(90, 95, 105), width=2)

        # Curves
        pts_buggy = [(map_x(t), map_y(HS_BUGGY[t])) for t in range(t_max + 1)]
        pts_k04 = [(map_x(t), map_y(HS_K04[t])) for t in range(t_max + 1)]
        pts_k06 = [(map_x(t), map_y(HS_K06[t])) for t in range(t_max + 1)]

        draw.line(pts_buggy, fill=(217, 119, 6), width=4)   # Amber/Orange
        draw.line(pts_k04, fill=(210, 40, 55), width=4)     # Crimson
        draw.line(pts_k06, fill=(13, 148, 136), width=4)    # Teal

        if t_max == 60:
            # Annotations on panel (a)
            bx, by = map_x(15), map_y(HS_BUGGY[15])
            draw.ellipse([bx - 5, by - 5, bx + 5, by + 5], fill=(217, 119, 6))
            draw.text((bx + 8, by + 4), "Buggy: -0.24 m", fill=(180, 83, 9), font=f_label)

            pkx, pky = map_x(30), map_y(HS_K04[30])
            draw.ellipse([pkx - 6, pky - 6, pkx + 6, pky + 6], fill=(210, 40, 55))
            draw.text((pkx + 8, pky - 24), "k=0.04: 3.12 m (OVERFLOW)", fill=(185, 28, 40), font=f_label)

            bpkx, bpky = map_x(45), map_y(HS_BUGGY[45])
            draw.ellipse([bpkx - 5, bpky - 5, bpkx + 5, bpky + 5], fill=(217, 119, 6))
            draw.text((bpkx - 165, bpky - 30), "Buggy false safe: 2.89 m", fill=(180, 83, 9), font=f_label)

            skx, sky = map_x(30), map_y(HS_K06[30])
            draw.ellipse([skx - 6, sky - 6, skx + 6, sky + 6], fill=(13, 148, 136))
            draw.text((skx + 10, sky + 4), "k=0.06: 2.77 m (SAFE)", fill=(15, 118, 110), font=f_label)
        else:
            # Annotations on panel (b)
            ex, ey = map_x(120), map_y(HS_BUGGY[120])
            draw.ellipse([ex - 5, ey - 5, ex + 5, ey + 5], fill=(217, 119, 6))
            draw.text((ex - 205, ey + 6), "Buggy at 120m: -0.11 m", fill=(180, 83, 9), font=f_label)

            sx, sy = map_x(120), map_y(HS_K06[120])
            draw.ellipse([sx - 5, sy - 5, sx + 5, sy + 5], fill=(13, 148, 136))
            draw.text((sx - 235, sy - 26), "Solution floors cleanly at 0.00 m", fill=(15, 118, 110), font=f_label)

    # Vertical Y-axis label
    draw.text((18, 375), "Depth\nh (m)", fill=(40, 50, 65), font=f_axis)

    # Shared Legend Bar at bottom
    ly = 748
    items = [
        ((217, 119, 6), "Starter Buggy (constant outflow=0.04, no floor guard)"),
        ((210, 40, 55), "Solution (Torricelli k=0.04 -> Overflow 3.12 m)"),
        ((13, 148, 136), "Solution Calibrated (Torricelli k=0.06 -> Safe 2.77 m)"),
    ]
    lx = 95
    for color, label in items:
        draw.line([(lx, ly + 10), (lx + 42, ly + 10)], fill=color, width=5)
        draw.text((lx + 52, ly), label, fill=(25, 35, 50), font=f_label)
        lx += 495

    img.save(out_path, format="PNG")


def generate_calibration_chart(out_path: Path):
    """Creates a 1500x760 chart comparing valve parameter k=0.03..0.07."""
    W, H = 1500, 760
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_title = get_font(28, bold=True)
    f_sub = get_font(20, bold=True)
    f_axis = get_font(18, bold=False)
    f_label = get_font(17, bold=True)

    draw.text(
        (60, 22),
        "Valve Calibration Experiment: Peak Water Depth Across Discharge Coefficient k",
        fill=(15, 35, 66),
        font=f_title,
    )
    draw.text(
        (60, 60),
        "Torricelli Law: outflow = k * sqrt(h)  |  Target: Keep Peak Depth Below H_max = 3.0 m",
        fill=(80, 95, 115),
        font=f_axis,
    )

    # Left panel: trajectories for k = 0.03..0.07 over 0..60 min
    x0, y0, x1, y1 = 100, 120, 860, 640
    ymin, ymax = 0.0, 3.8
    t_max = 60

    def map_x(t):
        return x0 + (t / t_max) * (x1 - x0)

    def map_y(val):
        return y1 - ((val - ymin) / (ymax - ymin)) * (y1 - y0)

    for yt in [0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5]:
        yy = map_y(yt)
        draw.line([(x0, yy), (x1, yy)], fill=(228, 232, 240), width=1)
        draw.text((x0 - 48, yy - 10), f"{yt:.1f}", fill=(60, 70, 85), font=f_axis)

    for xt in [0, 15, 30, 45, 60]:
        xx = map_x(xt)
        draw.line([(xx, y0), (xx, y1)], fill=(228, 232, 240), width=1)
        draw.text((xx - 12, y1 + 10), str(xt), fill=(60, 70, 85), font=f_axis)

    draw.rectangle([x0, y0, x1, y1], outline=(50, 65, 85), width=2)
    draw.text((x0, y0 - 30), "(a) 60-Min Tank Depth Curves", fill=(15, 35, 66), font=f_sub)
    draw.text(((x0 + x1) / 2 - 50, y1 + 40), "Time t (min)", fill=(40, 50, 65), font=f_axis)
    draw.text((20, 350), "Depth\n(m)", fill=(40, 50, 65), font=f_axis)

    y_lim = map_y(H_MAX)
    draw_dashed_line(draw, x0, y_lim, x1, y_lim, fill=(200, 35, 45), width=3)
    draw.text((x0 + 10, y_lim - 24), "H_max = 3.0 m", fill=(190, 25, 35), font=f_label)

    palette = [
        (153, 27, 27),    # 0.03
        (220, 38, 38),    # 0.04
        (217, 119, 6),    # 0.05
        (13, 148, 136),   # 0.06
        (37, 99, 235),    # 0.07
    ]
    for idx, row in enumerate(CALIBRATION_ROWS):
        pts = [(map_x(t), map_y(row["curve"][t])) for t in range(t_max + 1)]
        draw.line(pts, fill=palette[idx], width=4)
        p_end_y = map_y(row["curve"][30])
        draw.text(
            (map_x(30) + 12, p_end_y - 10 + (idx - 2) * 3),
            f"k={row['k']:.2f} ({row['peak']:.2f}m)",
            fill=palette[idx],
            font=f_label,
        )

    # Right panel: Peak Depth Bar Chart
    bx0, by0, bx1, by1 = 960, 120, 1440, 640
    for yt in [0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0, 3.5]:
        yy = by1 - ((yt - ymin) / (ymax - ymin)) * (by1 - by0)
        draw.line([(bx0, yy), (bx1, yy)], fill=(228, 232, 240), width=1)
        draw.text((bx0 - 48, yy - 10), f"{yt:.1f}", fill=(60, 70, 85), font=f_axis)

    draw.rectangle([bx0, by0, bx1, by1], outline=(50, 65, 85), width=2)
    draw.text((bx0, by0 - 30), "(b) Peak Depth vs. Safe Limit", fill=(15, 35, 66), font=f_sub)
    draw.text(((bx0 + bx1) / 2 - 90, by1 + 40), "Valve Coefficient k", fill=(40, 50, 65), font=f_axis)

    yb_lim = by1 - ((H_MAX - ymin) / (ymax - ymin)) * (by1 - by0)
    draw_dashed_line(draw, bx0, yb_lim, bx1, yb_lim, fill=(200, 35, 45), width=3)

    n_bars = len(CALIBRATION_ROWS)
    slot_w = (bx1 - bx0) / n_bars
    bar_w = slot_w * 0.56
    for idx, row in enumerate(CALIBRATION_ROWS):
        cx = bx0 + (idx + 0.5) * slot_w
        bar_h = ((row["peak"] - ymin) / (ymax - ymin)) * (by1 - by0)
        top_y = by1 - bar_h
        fill_c = (210, 40, 55) if row["overflow"] else (13, 148, 136)
        draw.rectangle([cx - bar_w / 2, top_y, cx + bar_w / 2, by1], fill=fill_c, outline=(30, 40, 55), width=1)
        draw.text((cx - 24, top_y - 24), f"{row['peak']:.2f}m", fill=fill_c, font=f_label)
        status = "OVER" if row["overflow"] else "SAFE"
        draw.text((cx - 22, top_y + 10), status, fill=(255, 255, 255), font=f_label)
        draw.text((cx - 20, by1 + 10), f"{row['k']:.2f}", fill=(40, 50, 65), font=f_axis)

    img.save(out_path, format="PNG")


def generate_system_diagram(out_path: Path):
    """Creates a clean 16:9 (1600x900) physical system schematic of the HK stormwater tank."""
    W, H = 1600, 900
    img = Image.new("RGB", (W, H), (248, 250, 252))
    draw = ImageDraw.Draw(img)

    f_title = get_font(30, bold=True)
    f_sub = get_font(18, bold=False)
    f_card_t = get_font(21, bold=True)
    f_body = get_font(17, bold=False)
    f_bold = get_font(17, bold=True)
    f_small = get_font(15, bold=False)

    # Top header banner
    draw.rectangle([0, 0, W, 94], fill=(15, 35, 66))
    draw.rectangle([0, 94, W, 100], fill=(13, 148, 136))
    draw.text(
        (50, 16),
        "Hong Kong Black Rainstorm Retention Tank — Physical Modelling System",
        fill=(255, 255, 255),
        font=f_title,
    )
    draw.text(
        (50, 56),
        "1-Minute Discrete Mass-Balance Model  |  Catchment Runoff Q_in(t) -> Underground Tank h(t) -> Torricelli Valve Q_out",
        fill=(148, 226, 213),
        font=f_sub,
    )

    # ------------------------------------------------------------------
    # ZONE 1 (Left): Catchment Roof / Hillside & Rain Inflow
    # ------------------------------------------------------------------
    draw.rounded_rectangle([40, 125, 495, 795], radius=16, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    draw.text((62, 142), "1. Catchment & Storm Inflow", fill=(15, 35, 66), font=f_card_t)

    # Storm cloud & rain streaks
    for cx, cy, r in [(155, 225, 32), (195, 210, 40), (245, 220, 34), (285, 230, 28)]:
        draw.ellipse([cx - r, cy - r, cx + r, cy + r], fill=(100, 116, 139))
    draw.rectangle([150, 225, 290, 258], fill=(100, 116, 139))
    draw.text((318, 205), "HKO Black Rain", fill=(185, 28, 40), font=f_bold)
    draw.text((318, 229), "I_peak = 90 mm/hr", fill=(185, 28, 40), font=f_small)

    for rx in [145, 180, 215, 250, 285]:
        draw.line([(rx, 268), (rx - 14, 318)], fill=(37, 99, 235), width=3)

    # Sloped roof / hillside catchment polygon
    draw.polygon([(70, 330), (445, 390), (445, 420), (70, 360)], fill=(203, 213, 225), outline=(71, 85, 105))
    draw.line([(75, 324), (440, 384)], fill=(37, 99, 235), width=5)
    draw.text((74, 434), "A_catch = 1200 m^2 (Roof & Courtyard)", fill=(15, 35, 66), font=f_bold)
    draw.text((74, 460), "C_runoff = 11.0 (Hillside Surge Factor)", fill=(37, 99, 235), font=f_bold)

    # Piecewise Rainfall Schedule card
    draw.rounded_rectangle([62, 505, 472, 685], radius=10, fill=(239, 246, 255), outline=(147, 197, 253), width=2)
    draw.text((78, 517), "Piecewise Rainfall Profile I(t):", fill=(15, 35, 66), font=f_bold)
    rain_lines = [
        "0 - 14 min:   5 mm/hr  (Light drizzle)",
        "15 - 29 min:  90 mm/hr (Black Rain peak)",
        "30 - 44 min:  15 mm/hr (Easing rain)",
        "45 - 120 min: 0 mm/hr  (Post-storm dry)",
    ]
    for idx, line in enumerate(rain_lines):
        col = (185, 28, 40) if idx == 1 else (51, 65, 85)
        draw.text((78, 548 + idx * 30), line, fill=col, font=f_small)

    # Inflow equation box
    draw.rounded_rectangle([62, 702, 472, 776], radius=10, fill=(240, 253, 250), outline=(13, 148, 136), width=2)
    draw.text((76, 712), "Inflow Depth Step (dt = 1 min):", fill=(13, 120, 110), font=f_bold)
    draw.text((76, 740), "dh_in = C_runoff*(A_catch/A_tank)*(I(t)/60000)", fill=(30, 41, 59), font=f_small)

    # Arrow from Catchment Zone -> Tank Zone
    draw.rectangle([495, 392, 565, 418], fill=(37, 99, 235))
    draw.polygon([(565, 378), (602, 405), (565, 432)], fill=(37, 99, 235))
    draw.text((505, 344), "Q_in(t)", fill=(29, 78, 216), font=f_bold)

    # ------------------------------------------------------------------
    # ZONE 2 (Center): Underground Retention Tank
    # ------------------------------------------------------------------
    draw.rounded_rectangle([605, 125, 1110, 795], radius=16, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    draw.text((630, 142), "2. Underground Retention Tank", fill=(15, 35, 66), font=f_card_t)

    # Mass-balance pill at top of tank zone
    draw.rounded_rectangle([630, 182, 1085, 240], radius=10, fill=(239, 246, 255), outline=(30, 64, 175), width=2)
    draw.text((646, 190), "Mass-Balance Update Rule (1-min Euler):", fill=(15, 35, 66), font=f_bold)
    draw.text((646, 214), "h(t+1) = max(0.0, h(t) + dh_in - Q_out)", fill=(29, 78, 216), font=f_small)

    # Tank cross-section box
    tx0, ty0, tx1, ty1 = 685, 275, 1035, 695
    # Water fill (~64% full, below H_max)
    water_top = 420
    draw.rectangle([tx0, water_top, tx1, ty1], fill=(186, 230, 253))
    draw.line([(tx0, water_top), (tx1, water_top)], fill=(2, 132, 199), width=4)

    # Concrete tank U-wall
    draw.line([(tx0, ty0), (tx0, ty1), (tx1, ty1), (tx1, ty0)], fill=(51, 65, 85), width=7)
    # Inlet waterfall splash inside tank
    draw.line([(tx0 + 18, 405), (tx0 + 36, water_top + 10)], fill=(37, 99, 235), width=5)

    # Safe Limit H_max = 3.0 m red dashed line
    hmax_y = 335
    draw_dashed_line(draw, tx0 - 15, hmax_y, tx1 + 15, hmax_y, fill=(210, 40, 55), width=4, dash=14, gap=8)
    draw.rounded_rectangle([735, 292, 990, 326], radius=6, fill=(254, 226, 226), outline=(210, 40, 55), width=2)
    draw.text((748, 299), "Safe Limit H_max = 3.0 m", fill=(185, 28, 40), font=f_bold)

    # Water depth arrow h(t)
    draw.line([(735, water_top + 6), (735, ty1 - 6)], fill=(15, 35, 66), width=3)
    draw.polygon([(735, water_top + 4), (728, water_top + 18), (742, water_top + 18)], fill=(15, 35, 66))
    draw.polygon([(735, ty1 - 4), (728, ty1 - 18), (742, ty1 - 18)], fill=(15, 35, 66))
    draw.text((750, 520), "Water Depth h(t)", fill=(15, 35, 66), font=f_bold)
    draw.text((750, 548), "Initial depth h0 = 0.15 m", fill=(51, 65, 85), font=f_small)
    draw.text((750, 574), "Safe volume = 240 m^3", fill=(51, 65, 85), font=f_small)

    # Tank base width dimension
    draw.line([(tx0, 725), (tx1, 725)], fill=(51, 65, 85), width=2)
    draw.line([(tx0, 715), (tx0, 735)], fill=(51, 65, 85), width=2)
    draw.line([(tx1, 715), (tx1, 735)], fill=(51, 65, 85), width=2)
    draw.text((740, 742), "Tank Base Area A_tank = 80 m^2", fill=(15, 35, 66), font=f_bold)

    # ------------------------------------------------------------------
    # ZONE 3 (Right): Torricelli Bottom Valve & Calibration Summary
    # ------------------------------------------------------------------
    # Drainage pipe exiting bottom-right of tank
    draw.rectangle([1035, 645, 1185, 678], fill=(13, 148, 136))
    draw.polygon([(1185, 632), (1222, 661), (1185, 690)], fill=(13, 148, 136))
    # Valve wheel symbol on pipe
    draw.rectangle([1120, 622, 1140, 692], fill=(15, 35, 66))
    draw.ellipse([1114, 608, 1146, 630], outline=(15, 35, 66), width=4)

    # Torricelli Valve Card (bottom right)
    draw.rounded_rectangle([1150, 445, 1560, 795], radius=16, fill=(240, 253, 250), outline=(13, 148, 136), width=2)
    draw.text((1172, 464), "3. Torricelli Bottom Valve", fill=(15, 35, 66), font=f_card_t)
    draw.text((1172, 504), "Q_out = k * sqrt(max(h, 0)) * dt", fill=(13, 120, 110), font=f_bold)
    draw.text((1172, 538), "Why sqrt(h)? Hydrostatic pressure", fill=(51, 65, 85), font=f_small)
    draw.text((1172, 560), "pushes water out faster when full,", fill=(51, 65, 85), font=f_small)
    draw.text((1172, 582), "and slows down as tank drains.", fill=(51, 65, 85), font=f_small)
    draw.text((1235, 650), "Outflow Q_out", fill=(13, 120, 110), font=f_bold)
    draw.text((1172, 712), "Buggy Starter: constant 0.04 m/min", fill=(180, 83, 9), font=f_small)
    draw.text((1172, 738), "-> Negative depth (-0.24 m, -0.11 m)", fill=(180, 83, 9), font=f_small)

    # Valve Calibration Outcome Card (top right)
    draw.rounded_rectangle([1150, 125, 1560, 418], radius=16, fill=(255, 255, 255), outline=(203, 213, 225), width=2)
    draw.text((1172, 144), "Simulation Outcomes (0-120 min)", fill=(15, 35, 66), font=f_card_t)

    outcomes = [
        ("Starter Buggy (const 0.04):", "Peak 2.89 m (FALSE SAFE!)", (180, 83, 9), (255, 247, 237)),
        ("Fixed Valve (k = 0.04):", "Peak 3.12 m (OVERFLOW!)", (185, 28, 40), (254, 242, 242)),
        ("Calibrated (k = 0.06):", "Peak 2.77 m (SAFE, +0.23 m)", (13, 120, 110), (240, 253, 250)),
    ]
    for idx, (lbl, val, fg, bg) in enumerate(outcomes):
        oy = 192 + idx * 70
        draw.rounded_rectangle([1170, oy, 1540, oy + 58], radius=8, fill=bg, outline=fg, width=1)
        draw.text((1182, oy + 6), lbl, fill=(30, 41, 59), font=f_small)
        draw.text((1182, oy + 29), val, fill=fg, font=f_bold)

    # Bottom footer strip
    draw.rounded_rectangle([40, 820, 1560, 875], radius=10, fill=(15, 35, 66))
    draw.text(
        (70, 837),
        "EdUHK INT6064 STEM Modelling  |  PRIMM Pedagogy  |  Storm Peak: 0-60 min  |  Post-Storm Recovery Check: 0-120 min",
        fill=(226, 232, 240),
        font=f_small,
    )

    img.save(out_path, format="PNG")


def generate_starter_buggy_png_b64() -> str:
    """Renders the 2-panel Buggy Starter plot (60m & 120m) to PNG and returns Base64."""
    W, H = 1200, 450
    img = Image.new("RGB", (W, H), (255, 255, 255))
    draw = ImageDraw.Draw(img)

    f_sub = get_font(17, bold=True)
    f_axis = get_font(13, bold=False)
    f_label = get_font(13, bold=True)

    panels = [
        ("60-Min Black Rainstorm (Buggy)", (75, 45, 555, 385), 60, [0, 15, 30, 45, 60]),
        ("120-Min Post-Storm Check (Buggy)", (665, 45, 1155, 385), 120, [0, 30, 60, 90, 120]),
    ]
    ymin, ymax = -0.5, 3.3

    for title, (x0, y0, x1, y1), t_max, x_ticks in panels:
        def mx(t):
            return x0 + (t / t_max) * (x1 - x0)

        def my(v):
            return y1 - ((v - ymin) / (ymax - ymin)) * (y1 - y0)

        for yt in [-0.5, 0.0, 0.5, 1.0, 1.5, 2.0, 2.5, 3.0]:
            yy = my(yt)
            draw.line([(x0, yy), (x1, yy)], fill=(228, 232, 240), width=1)
            draw.text((x0 - 42, yy - 7), f"{yt:.1f}", fill=(60, 70, 85), font=f_axis)

        for xt in x_ticks:
            xx = mx(xt)
            draw.line([(xx, y0), (xx, y1)], fill=(228, 232, 240), width=1)
            draw.text((xx - 8, y1 + 8), str(xt), fill=(60, 70, 85), font=f_axis)

        draw.rectangle([x0, y0, x1, y1], outline=(55, 65, 81), width=2)
        draw.text((x0 + 80, y0 - 28), title, fill=(15, 35, 66), font=f_sub)
        draw.text(((x0 + x1) / 2 - 35, y1 + 28), "Time (min)", fill=(40, 50, 65), font=f_axis)

        draw.line([(x0, my(0.0)), (x1, my(0.0))], fill=(120, 125, 135), width=2)
        draw_dashed_line(draw, x0, my(H_MAX), x1, my(H_MAX), fill=(210, 40, 55), width=2, dash=10, gap=7)

        pts = [(mx(t), my(HS_BUGGY[t])) for t in range(t_max + 1)]
        draw.line(pts, fill=(217, 119, 6), width=3)

        # Compact legend top-left
        draw.rounded_rectangle([x0 + 10, y0 + 10, x0 + 185, y0 + 56], radius=4, fill=(255, 255, 255), outline=(203, 213, 225))
        draw.line([(x0 + 18, y0 + 23), (x0 + 44, y0 + 23)], fill=(217, 119, 6), width=3)
        draw.text((x0 + 50, y0 + 16), "Buggy Model", fill=(30, 41, 59), font=f_axis)
        draw_dashed_line(draw, x0 + 18, y0 + 43, x0 + 44, y0 + 43, fill=(210, 40, 55), width=2, dash=6, gap=4)
        draw.text((x0 + 50, y0 + 36), "Safe Limit (3.0 m)", fill=(30, 41, 59), font=f_axis)

        if t_max == 60:
            draw.text((mx(15) + 6, my(HS_BUGGY[15]) - 18), f"{HS_BUGGY[15]:.2f}m", fill=(180, 83, 9), font=f_label)
            draw.text((mx(45) - 45, my(HS_BUGGY[45]) - 20), f"{HS_BUGGY[45]:.2f}m", fill=(180, 83, 9), font=f_label)
        else:
            draw.text((mx(120) - 55, my(HS_BUGGY[120]) - 20), f"{HS_BUGGY[120]:.2f}m", fill=(180, 83, 9), font=f_label)

    draw.text((8, 195), "Depth\nh (m)", fill=(40, 50, 65), font=f_axis)
    buf = io.BytesIO()
    img.save(buf, format="PNG")
    return base64.b64encode(buf.getvalue()).decode("ascii")


def png_file_to_b64(path: Path) -> str:
    return base64.b64encode(path.read_bytes()).decode("ascii")


CMP_CHART = CHART_DIR / "stormwater_comparison.png"
CAL_CHART = CHART_DIR / "calibration_k_chart.png"
SYS_DIAGRAM = CHART_DIR / "system_diagram.png"
generate_comparison_chart(CMP_CHART)
generate_calibration_chart(CAL_CHART)
generate_system_diagram(SYS_DIAGRAM)

# ---------------------------------------------------------------------------
# 1 & 2. Jupyter Notebooks (.ipynb)
# ---------------------------------------------------------------------------
def md_cell(source_lines):
    return {
        "cell_type": "markdown",
        "metadata": {},
        "source": [line + "\n" for line in source_lines[:-1]] + ([source_lines[-1]] if source_lines else []),
    }


def code_cell(source_lines, execution_count=None, outputs=None):
    return {
        "cell_type": "code",
        "execution_count": execution_count,
        "metadata": {},
        "outputs": outputs if outputs is not None else [],
        "source": [line + "\n" for line in source_lines[:-1]] + ([source_lines[-1]] if source_lines else []),
    }


def stream_output(lines):
    return {
        "output_type": "stream",
        "name": "stdout",
        "text": [line + "\n" for line in lines],
    }


def png_output(b64_str: str, label: str = "<Figure size 1200x450 with 2 Axes>"):
    return {
        "output_type": "display_data",
        "data": {
            "image/png": b64_str,
            "text/plain": [label],
        },
        "metadata": {},
    }


def make_notebook(cells):
    return {
        "cells": cells,
        "metadata": {
            "kernelspec": {
                "display_name": "Python 3",
                "language": "python",
                "name": "python3",
            },
            "language_info": {
                "name": "python",
                "version": "3.10.0",
            },
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }


def build_notebooks():
    # Compute exact stdout strings dynamically from the simulation model
    min_60_buggy = min(HS_BUGGY[:61])
    peak_60_buggy = max(HS_BUGGY[:61])
    t_peak_buggy = HS_BUGGY[:61].index(peak_60_buggy)
    starter_stdout = [
        "=== BUGGY STARTER MODEL SUMMARY ===",
        f"Depth at t=15 min (after light drizzle): {HS_BUGGY[15]:.2f} m",
        f"Minimum depth (0-60 min):                {min_60_buggy:.2f} m",
        f"Predicted Peak Depth (0-60 min):         {peak_60_buggy:.2f} m at t={t_peak_buggy} min",
        f"Predicted Overflow (> {H_MAX} m)?          {peak_60_buggy > H_MAX}",
        f"Depth at t=120 min (post-storm):         {HS_BUGGY[120]:.2f} m",
    ]
    starter_b64 = generate_starter_buggy_png_b64()
    cmp_b64 = png_file_to_b64(CMP_CHART)
    cal_b64 = png_file_to_b64(CAL_CHART)

    solution_stdout = ["=== MODEL COMPARISON TABLE ==="]
    for label, arr in [("Buggy Starter", HS_BUGGY), ("Solution k=0.04", HS_K04), ("Solution k=0.06", HS_K06)]:
        pk = max(arr[:61])
        tpk = arr[:61].index(pk)
        solution_stdout.append(
            f"{label:16s} | t=15m: {arr[15]:6.2f}m | Peak: {pk:5.2f}m (t={tpk:2d}m) | Overflow: {str(pk > H_MAX):5s} | t=120m: {arr[120]:6.2f}m"
        )
    solution_stdout.append("")
    solution_stdout.append("=== VALVE CALIBRATION EXPERIMENT (k = 0.03 to 0.07) ===")
    for row in CALIBRATION_ROWS:
        status = "OVERFLOW" if row["overflow"] else "SAFE"
        solution_stdout.append(
            f"k={row['k']:.2f} | Peak={row['peak']:.2f} m (at t={row['t_peak']} min) | {status:8s} | t=60m={row['h60']:.2f} m | t=120m={row['h120']:.2f} m"
        )

    starter_cells = [
        md_cell([
            "# Can Our Retention Tank Handle a Black Rainstorm?",
            "## Modelling Stormwater Drainage in Hong Kong (STARTER - Buggy Version)",
            "",
            "**Target Class:** HK Secondary 3–4 (Ages 14–16) | Integrated Science / Mathematics / ICT  ",
            "**Pedagogical Approach:** PRIMM (Predict → Run → Investigate → Modify → Make)",
            "",
            "### Scenario",
            "When the Hong Kong Observatory issues a **Black Rainstorm Warning** (rainfall exceeding 70 mm/hr), school campuses built on sloped urban terrain face intense runoff surges. An underground stormwater retention tank collects water from a roof/courtyard catchment (`A_catch = 1200 m²`, concentrated with surrounding slope runoff `C_runoff = 11.0`) into a tank of base area `A_tank = 80 m²` with safe overflow height `H_max = 3.0 m`.",
            "",
            "---",
            "### Step 1: PREDICT (Before running any code!)",
            "Read the code cells below carefully and answer Questions 1–2 on your **Student Worksheet**:",
            "1. What happens to rainfall intensity `I(t)` between `t = 15` and `t = 30` min, and after `t = 45` min?",
            "2. Look at `update_depth()` below. Notice `outflow = 0.04`. Does a real drain release water at the same speed whether the tank is almost empty (`h = 0.1 m`) or almost full (`h = 2.8 m`)?",
            "3. Predict whether the tank will overflow (`h > 3.0 m`) or show any weird behaviour when rain is light or stops."
        ]),
        code_cell([
            "import math",
            "import matplotlib.pyplot as plt",
            "",
            "# --- Physical Constants ---",
            "A_CATCH = 1200.0   # Catchment roof/courtyard area (m^2)",
            "A_TANK = 80.0      # Retention tank base area (m^2)",
            "H_MAX = 3.0        # Safe overflow limit (m)",
            "C_RUNOFF = 11.0    # Urban hillside runoff concentration multiplier",
            "H0 = 0.15          # Initial water depth before storm (m)",
            "DT = 1.0           # Discrete time step (1 minute)",
            "",
            "def rainfall_intensity(t):",
            "    \"\"\"Piecewise HK Black Rainstorm profile I(t) in mm/hr.\"\"\"",
            "    if t < 15:",
            "        return 5.0    # Pre-storm light drizzle",
            "    elif t < 30:",
            "        return 90.0   # Black Rainstorm peak (>70 mm/hr)",
            "    elif t < 45:",
            "        return 15.0   # Easing rain",
            "    else:",
            "        return 0.0    # Rain stops after t = 45 min",
            "",
            "def update_depth(h, rain_mm_hr):",
            "    \"\"\"Compute next minute water depth (CONTAINS 2 INTENTIONAL BUGS!).\"\"\"",
            "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT",
            "    # BUG 1: Constant outflow ignores Torricelli's Law (outflow = k * sqrt(h))",
            "    outflow = 0.04 * DT",
            "    # BUG 2: No lower-bound max(0.0, ...) guard, so depth can go negative!",
            "    new_h = h + dh_in - outflow",
            "    return new_h",
            "",
            "def run_simulation(total_minutes=120):",
            "    times = list(range(total_minutes + 1))",
            "    depths = [H0]",
            "    h = H0",
            "    for t in range(total_minutes):",
            "        h = update_depth(h, rainfall_intensity(t))",
            "        depths.append(h)",
            "    return times, depths"
        ], execution_count=1, outputs=[]),
        md_cell([
            "### Step 2: RUN & OBSERVE",
            "Run the cell below to execute the 60-minute Black Rainstorm simulation and a 120-minute post-storm drainage check. Record the printed metrics on your worksheet!"
        ]),
        code_cell([
            "times, depths_buggy = run_simulation(total_minutes=120)",
            "",
            "min_60 = min(depths_buggy[:61])",
            "peak_60 = max(depths_buggy[:61])",
            "t_peak = depths_buggy[:61].index(peak_60)",
            "",
            "print('=== BUGGY STARTER MODEL SUMMARY ===')",
            "print(f'Depth at t=15 min (after light drizzle): {depths_buggy[15]:.2f} m')",
            "print(f'Minimum depth (0-60 min):                {min_60:.2f} m')",
            "print(f'Predicted Peak Depth (0-60 min):         {peak_60:.2f} m at t={t_peak} min')",
            "print(f'Predicted Overflow (> {H_MAX} m)?          {peak_60 > H_MAX}')",
            "print(f'Depth at t=120 min (post-storm):         {depths_buggy[120]:.2f} m')",
            "",
            "fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12, 4.5))",
            "ax1.plot(times[:61], depths_buggy[:61], color='darkorange', lw=2.5, label='Buggy Model')",
            "ax1.axhline(H_MAX, color='red', ls='--', label='Safe Limit (3.0 m)')",
            "ax1.axhline(0.0, color='gray', lw=1)",
            "ax1.set_title('60-Min Black Rainstorm (Buggy)')",
            "ax1.set_xlabel('Time (min)')",
            "ax1.set_ylabel('Water Depth h (m)')",
            "ax1.legend(); ax1.grid(alpha=0.3)",
            "",
            "ax2.plot(times, depths_buggy, color='darkorange', lw=2.5, label='Buggy Model')",
            "ax2.axhline(H_MAX, color='red', ls='--', label='Safe Limit (3.0 m)')",
            "ax2.axhline(0.0, color='gray', lw=1)",
            "ax2.set_title('120-Min Post-Storm Check (Buggy)')",
            "ax2.set_xlabel('Time (min)')",
            "ax2.legend(); ax2.grid(alpha=0.3)",
            "plt.tight_layout()",
            "plt.show()"
        ], execution_count=2, outputs=[
            stream_output(starter_stdout),
            png_output(starter_b64, "<Figure size 1200x450 with 2 Axes>"),
        ]),
        md_cell([
            "### Step 3: INVESTIGATE (Debugging)",
            "Look closely at your graph and printed summary:",
            "1. Why did `depths_buggy[15]` become **negative (`-0.24 m`)** and `depths_buggy[120]` drop to **`-0.11 m`**?",
            "2. Because the buggy tank 'borrowed' negative water depth before the storm peak, it predicted a peak of **`2.89 m`** (falsely appearing safe below `3.0 m`!).",
            "3. According to **Torricelli's Law**, drainage speed depends on water pressure, so `outflow = k * sqrt(h)`.",
            "",
            "---",
            "### Step 4: MODIFY & MAKE (Fix the Bugs and Calibrate Valve `k`)",
            "Complete the `TODO` lines below to fix both physics bugs and compare `k = 0.04` vs `k = 0.06`!"
        ]),
        code_cell([
            "def update_depth_fixed(h, rain_mm_hr, k=0.04):",
            "    \"\"\"TODO: Fix Bug 1 (Torricelli's Law) and Bug 2 (non-negative floor guard).\"\"\"",
            "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT",
            "    # TODO 1: Replace constant 0.04 with Torricelli's Law: k * math.sqrt(max(h, 0.0)) * DT",
            "    outflow = 0.04 * DT  # <-- EDIT THIS LINE",
            "    # TODO 2: Wrap new_h in max(0.0, ...) so water depth cannot go negative",
            "    new_h = h + dh_in - outflow  # <-- EDIT THIS LINE",
            "    return new_h",
            "",
            "# Once fixed, test k = 0.04 vs k = 0.06:",
            "for k_test in [0.04, 0.06]:",
            "    h = H0",
            "    curve = [h]",
            "    for t in range(120):",
            "        h = update_depth_fixed(h, rainfall_intensity(t), k=k_test)",
            "        curve.append(h)",
            "    print(f'k={k_test:.2f} -> Peak={max(curve[:61]):.2f} m | Overflow={max(curve[:61]) > H_MAX} | End(120m)={curve[120]:.2f} m')"
        ], execution_count=None, outputs=[]),
        md_cell([
            "### Step 5: SELF-TEST VERIFICATION (One-Click Debug Check)",
            "After completing `TODO 1` and `TODO 2` above, run the cell below. If all assertions pass, your Torricelli physics fix and boundary guard are verified!"
        ]),
        code_cell([
            "def _run_fixed_check(k_val):",
            "    h = H0",
            "    hs = [h]",
            "    for t in range(120):",
            "        h = update_depth_fixed(h, rainfall_intensity(t), k=k_val)",
            "        hs.append(h)",
            "    return hs",
            "",
            "hs_04 = _run_fixed_check(0.04)",
            "hs_06 = _run_fixed_check(0.06)",
            "",
            "assert min(hs_04) >= 0.0, f'Bug 2 not fixed: depth went negative ({min(hs_04):.2f} m)!'",
            "assert min(hs_06) >= 0.0, f'Bug 2 not fixed: k=0.06 depth went negative ({min(hs_06):.2f} m)!'",
            "assert abs(max(hs_04[:61]) - 3.12) < 0.02, (",
            "    f'Bug 1 not fixed: expected k=0.04 peak ~3.12 m (Torricelli), got {max(hs_04[:61]):.2f} m'",
            ")",
            "assert max(hs_06[:61]) < H_MAX, (",
            "    f'Calibration check failed: expected k=0.06 peak < {H_MAX} m, got {max(hs_06[:61]):.2f} m'",
            ")",
            "assert hs_06[120] >= 0.0, 'Post-storm depth cannot be negative!'",
            "print('ALL SELF-TESTS PASSED! Torricelli Law & non-negative guard verified.')",
            "print(f'Verified peaks: k=0.04 -> {max(hs_04[:61]):.2f} m (OVERFLOW) | k=0.06 -> {max(hs_06[:61]):.2f} m (SAFE)')"
        ], execution_count=None, outputs=[]),
    ]

    solution_cells = [
        md_cell([
            "# Can Our Retention Tank Handle a Black Rainstorm?",
            "## Modelling Stormwater Drainage in Hong Kong (SOLUTION & Calibration)",
            "",
            "**Target Class:** HK Secondary 3–4 (Ages 14–16) | Integrated Science / Mathematics / ICT  ",
            "**Key Fixes Implemented:**",
            "1. **Torricelli's Law:** `outflow = k * math.sqrt(max(h, 0.0)) * DT`",
            "2. **Physical Boundary Guard:** `new_h = max(0.0, h + dh_in - outflow)`",
            "3. **Valve Calibration:** Comparing `k = 0.03, 0.04, 0.05, 0.06, 0.07` to keep peak depth below `H_max = 3.0 m`."
        ]),
        code_cell([
            "import math",
            "import matplotlib.pyplot as plt",
            "",
            "A_CATCH = 1200.0",
            "A_TANK = 80.0",
            "H_MAX = 3.0",
            "C_RUNOFF = 11.0",
            "H0 = 0.15",
            "DT = 1.0",
            "",
            "def rainfall_intensity(t):",
            "    if t < 15:",
            "        return 5.0",
            "    elif t < 30:",
            "        return 90.0",
            "    elif t < 45:",
            "        return 15.0",
            "    else:",
            "        return 0.0",
            "",
            "def update_depth_buggy(h, rain_mm_hr):",
            "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT",
            "    return h + dh_in - 0.04 * DT",
            "",
            "def update_depth(h, rain_mm_hr, k=0.04):",
            "    \"\"\"Fixed stormwater tank step using Torricelli's Law and non-negative guard.\"\"\"",
            "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) * (rain_mm_hr / 60000.0) * DT",
            "    outflow = k * math.sqrt(max(h, 0.0)) * DT",
            "    return max(0.0, h + dh_in - outflow)",
            "",
            "def simulate(mode='solution', k=0.04, total_minutes=120):",
            "    times = list(range(total_minutes + 1))",
            "    depths = [H0]",
            "    h = H0",
            "    for t in range(total_minutes):",
            "        rain = rainfall_intensity(t)",
            "        h = update_depth_buggy(h, rain) if mode == 'buggy' else update_depth(h, rain, k=k)",
            "        depths.append(h)",
            "    return times, depths"
        ], execution_count=1, outputs=[]),
        code_cell([
            "times, hs_buggy = simulate('buggy', total_minutes=120)",
            "_, hs_k04 = simulate('solution', k=0.04, total_minutes=120)",
            "_, hs_k06 = simulate('solution', k=0.06, total_minutes=120)",
            "",
            "print('=== MODEL COMPARISON TABLE ===')",
            "for label, arr in [('Buggy Starter', hs_buggy), ('Solution k=0.04', hs_k04), ('Solution k=0.06', hs_k06)]:",
            "    pk = max(arr[:61])",
            "    tpk = arr[:61].index(pk)",
            "    print(f'{label:16s} | t=15m: {arr[15]:6.2f}m | Peak: {pk:5.2f}m (t={tpk:2d}m) | Overflow: {str(pk > H_MAX):5s} | t=120m: {arr[120]:6.2f}m')",
            "",
            "print('\\n=== VALVE CALIBRATION EXPERIMENT (k = 0.03 to 0.07) ===')",
            "ks = [0.03, 0.04, 0.05, 0.06, 0.07]",
            "peaks = []",
            "for kv in ks:",
            "    _, arr = simulate('solution', k=kv, total_minutes=120)",
            "    pk = max(arr[:61])",
            "    peaks.append(pk)",
            "    status = 'OVERFLOW' if pk > H_MAX else 'SAFE'",
            "    print(f'k={kv:.2f} | Peak={pk:.2f} m (at t={arr[:61].index(pk)} min) | {status:8s} | t=60m={arr[60]:.2f} m | t=120m={arr[120]:.2f} m')"
        ], execution_count=2, outputs=[stream_output(solution_stdout)]),
        code_cell([
            "# Visual Comparison: Buggy vs Solution (k=0.04 & k=0.06)",
            "fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 4.8))",
            "",
            "ax1.plot(times[:61], hs_buggy[:61], color='#d97706', lw=2.5, label='Buggy (const 0.04)')",
            "ax1.plot(times[:61], hs_k04[:61], color='#dc2626', lw=2.5, label='Solution (k=0.04, Overflow 3.12m)')",
            "ax1.plot(times[:61], hs_k06[:61], color='#0d9488', lw=2.5, label='Solution (k=0.06, Safe 2.77m)')",
            "ax1.axhline(H_MAX, color='red', ls='--', label='Safe Limit 3.0m')",
            "ax1.axhline(0.0, color='gray', lw=1)",
            "ax1.set_title('60-Min Black Rainstorm Comparison')",
            "ax1.set_xlabel('Time (min)'); ax1.set_ylabel('Water Depth h (m)')",
            "ax1.legend(fontsize=8.5); ax1.grid(alpha=0.3)",
            "",
            "ax2.plot(times, hs_buggy, color='#d97706', lw=2.5, label='Buggy (-0.11m at 120m)')",
            "ax2.plot(times, hs_k04, color='#dc2626', lw=2.5, label='Solution k=0.04')",
            "ax2.plot(times, hs_k06, color='#0d9488', lw=2.5, label='Solution k=0.06')",
            "ax2.axhline(H_MAX, color='red', ls='--')",
            "ax2.axhline(0.0, color='gray', lw=1)",
            "ax2.set_title('120-Min Post-Storm Drainage Check')",
            "ax2.set_xlabel('Time (min)'); ax2.set_ylabel('Water Depth h (m)')",
            "ax2.legend(fontsize=8.5); ax2.grid(alpha=0.3)",
            "plt.tight_layout()",
            "plt.show()"
        ], execution_count=3, outputs=[png_output(cmp_b64, "<Figure size 1600x820 with 2 Axes>")]),
        code_cell([
            "# Valve Calibration Sweep Plot (k = 0.03 to 0.07)",
            "fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 4.8))",
            "for kv in ks:",
            "    _, arr = simulate('solution', k=kv, total_minutes=120)",
            "    ax1.plot(times[:61], arr[:61], lw=2.2, label=f'k={kv:.2f} (peak {max(arr[:61]):.2f}m)')",
            "ax1.axhline(H_MAX, color='red', ls='--', label='H_max = 3.0m')",
            "ax1.set_title('60-Min Tank Depth Curves')",
            "ax1.set_xlabel('Time (min)'); ax1.set_ylabel('Depth (m)')",
            "ax1.legend(fontsize=8.5); ax1.grid(alpha=0.3)",
            "",
            "colors = ['#dc2626' if p > H_MAX else '#0d9488' for p in peaks]",
            "ax2.bar([f'{kv:.2f}' for kv in ks], peaks, color=colors)",
            "ax2.axhline(H_MAX, color='red', ls='--', label='H_max = 3.0m')",
            "ax2.set_title('Peak Depth vs. Safe Limit')",
            "ax2.set_xlabel('Valve Coefficient k'); ax2.set_ylabel('Peak Depth (m)')",
            "ax2.grid(axis='y', alpha=0.3)",
            "plt.tight_layout()",
            "plt.show()"
        ], execution_count=4, outputs=[png_output(cal_b64, "<Figure size 1500x760 with 2 Axes>")]),
        md_cell([
            "### Extension Challenge (Make & Evaluate)",
            "1. Modify the simulation to track **cumulative spilled volume (m³)** whenever `h > H_MAX`.",
            "2. Evaluate two physical limitations of our 1D tank model: (a) we simplified upstream hillside runoff using a constant `C_runoff = 11.0`, and (b) real stormwater pipes experience downstream tidal/culvert backpressure during high tide in Victoria Harbour."
        ]),
    ]

    with open(ARTIFACT_DIR / "Stormwater_Tank_STARTER_buggy.ipynb", "w", encoding="utf-8") as f:
        json.dump(make_notebook(starter_cells), f, indent=2, ensure_ascii=False)

    with open(ARTIFACT_DIR / "Stormwater_Tank_SOLUTION.ipynb", "w", encoding="utf-8") as f:
        json.dump(make_notebook(solution_cells), f, indent=2, ensure_ascii=False)


# ---------------------------------------------------------------------------
# Word Document Helpers
# ---------------------------------------------------------------------------
NAVY = RGBColor(15, 35, 66)
TEAL = RGBColor(13, 120, 110)
DARK_TEXT = RGBColor(30, 41, 59)
MUTED = RGBColor(90, 102, 120)


def set_cell_shading(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=90, bottom=90, left=130, right=130):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def style_doc_base(doc: Document):
    for section in doc.sections:
        section.top_margin = Inches(0.8)
        section.bottom_margin = Inches(0.8)
        section.left_margin = Inches(0.85)
        section.right_margin = Inches(0.85)
    normal = doc.styles["Normal"]
    normal.font.name = "Calibri"
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = DARK_TEXT
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.15


def add_doc_title(doc: Document, title: str, subtitle: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run(title)
    r.bold = True
    r.font.size = Pt(18)
    r.font.color.rgb = NAVY

    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(10)
    r2 = p2.add_run(subtitle)
    r2.font.size = Pt(10.5)
    r2.font.color.rgb = TEAL
    r2.bold = True


def add_h1(doc: Document, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(13)
    r.font.color.rgb = NAVY
    # bottom border accent
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="6" w:space="2" w:color="0D9488"/></w:pBdr>')
    pPr.append(pBdr)
    return p


def add_h2(doc: Document, text: str):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(11)
    r.font.color.rgb = TEAL
    return p


def add_bullet(doc: Document, lead: str, body: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(3)
    if lead:
        r1 = p.add_run(lead + " ")
        r1.bold = True
        r1.font.color.rgb = NAVY
    r2 = p.add_run(body)
    r2.font.color.rgb = DARK_TEXT
    return p


def add_callout(doc: Document, title: str, body: str, bg="EFF6FF", border="1D4ED8"):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_shading(cell, bg)
    set_cell_margins(cell, 110, 110, 160, 140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="18" w:space="0" w:color="{border}"/>'
        f'<w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(2)
    r_t = p.add_run(title + "\n")
    r_t.bold = True
    r_t.font.color.rgb = NAVY
    r_b = p.add_run(body)
    r_b.font.color.rgb = DARK_TEXT
    doc.add_paragraph().paragraph_format.space_after = Pt(2)


def add_styled_table(doc: Document, headers, rows, col_widths=None):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.style = "Table Grid"
    # Header
    for j, h in enumerate(headers):
        c = tbl.cell(0, j)
        set_cell_shading(c, "0F2342")
        set_cell_margins(c, 80, 80, 100, 100)
        p = c.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.bold = True
        r.font.size = Pt(9.5)
        r.font.color.rgb = RGBColor(255, 255, 255)
        if col_widths:
            c.width = Inches(col_widths[j])

    for i, row in enumerate(rows):
        bg = "F8FAFC" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row):
            c = tbl.cell(i + 1, j)
            set_cell_shading(c, bg)
            set_cell_margins(c, 70, 70, 100, 100)
            p = c.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            r.font.size = Pt(9.5)
            r.font.color.rgb = DARK_TEXT
            if col_widths:
                c.width = Inches(col_widths[j])
    doc.add_paragraph().paragraph_format.space_after = Pt(3)
    return tbl


# ---------------------------------------------------------------------------
# 3. Teacher_Notes_and_Lesson_Materials.docx
# ---------------------------------------------------------------------------
def build_teacher_notes():
    doc = Document()
    style_doc_base(doc)

    add_doc_title(
        doc,
        "Teacher Notes & Lesson Materials: Can Our Retention Tank Handle a Black Rainstorm?",
        "EdUHK INT6064 Individual Teaching Module | HK Secondary 3–4 (Ages 14–16) | 60-Minute Single Period",
    )

    add_h1(doc, "1. Lesson Overview & Curriculum Alignment")
    add_styled_table(
        doc,
        ["Attribute", "Specification"],
        [
            ["Topic", "Can Our Retention Tank Handle a Black Rainstorm? Modelling Stormwater Drainage in Hong Kong"],
            ["Target Learners", "Hong Kong Secondary 3–4 (S3–S4, ages 14–16); mixed-ability STEM / ICT class"],
            ["Subject Integration", "Integrated Science (Hydrology & Fluid Pressure), Mathematics (Functions & Rates), ICT (Python Simulation)"],
            ["Duration", "60 minutes (single lesson period)"],
            ["Platform", "Python 3 in Google Colab / Jupyter Notebook (.ipynb)"],
            ["Pedagogical Framework", "PRIMM (Sentance et al., 2019) + Use–Modify–Create (Lee et al., 2011)"],
            ["CT Frameworks", "CT-in-STEM Taxonomy (Weintrop et al., 2016) + Curriculum CT Pillars (Kong, 2016)"],
        ],
        col_widths=[1.8, 5.0],
    )

    add_h1(doc, "2. Intended Learning Outcomes (ILOs)")
    add_bullet(doc, "ILO1 (Physics & Engineering):", "Explain why stormwater drainage rate depends on water depth via Torricelli's Law (Q_out = k·√h) rather than remaining constant.")
    add_bullet(doc, "ILO2 (Mathematical Modelling):", "Translate a piecewise Hong Kong Black Rainstorm intensity curve I(t) and discrete time step (Δt = 1 min) into an iterative mass-balance update rule.")
    add_bullet(doc, "ILO3 (Computational Thinking & Debugging):", "Diagnose physical and boundary-condition bugs in code (constant outflow distortion and negative water depth) using trace tables and visual plots.")
    add_bullet(doc, "ILO4 (Parameter Calibration & Evaluation):", "Calibrate valve coefficient k in Python to prevent overflow (h ≤ 3.0 m) and critically evaluate modelling assumptions.")

    add_h1(doc, "3. Platform Selection Rationale (Python / Google Colab)")
    p = doc.add_paragraph(
        "Python inside Google Colab/Jupyter Notebook is selected over block-based tools (Scratch, Micro:bit) or spreadsheets for three pedagogical reasons aligned with Weintrop et al. (2016) and Hong Kong EDB secondary ICT guidelines:"
    )
    add_bullet(doc, "Authentic STEM Syntax:", "Expressions like outflow = k * math.sqrt(max(h, 0.0)) mirror standard algebraic notation used in S3–S4 Physics and Mathematics.")
    add_bullet(doc, "Zero-Install Classroom Access:", "Google Colab runs in any school browser without local Python setup, allowing students to focus immediately on PRIMM investigation.")
    add_bullet(doc, "Interactive Scientific Plotting:", "Matplotlib plots expose physical bugs visually (e.g., negative water depth at -0.24 m and peak timing shift) within seconds.")

    add_h1(doc, "4. Mathematical Model & Embedded Simulation Reference")
    p = doc.add_paragraph(
        "The campus underground retention tank (base area A_tank = 80 m², safe limit H_max = 3.0 m, initial depth h₀ = 0.15 m) receives concentrated stormwater from a school roof/courtyard catchment (A_catch = 1200 m²) plus surrounding sloped terrain runoff (concentration multiplier C_runoff = 11.0). Rainfall I(t) follows four piecewise stages: 5 mm/hr (0–14 min), 90 mm/hr Black Rainstorm peak (15–29 min), 15 mm/hr easing rain (30–44 min), and 0 mm/hr (t ≥ 45 min)."
    )
    add_bullet(doc, "Inflow depth rise per minute:", "Δh_in(t) = C_runoff × (A_catch / A_tank) × (I(t) / 60000) × Δt")
    add_bullet(doc, "Buggy Starter update_depth():", "outflow = 0.04; h_next = h + Δh_in − outflow  (constant drainage + no lower bound)")
    add_bullet(doc, "Fixed Solution update_depth():", "outflow = k × √(max(h, 0.0)); h_next = max(0.0, h + Δh_in − outflow)")

    p_sys = doc.add_paragraph()
    p_sys.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_sys.add_run().add_picture(str(SYS_DIAGRAM), width=Inches(6.5))
    cap_sys = doc.add_paragraph("Figure 1. Physical modelling system schematic: catchment runoff inflow, underground retention tank, and Torricelli bottom drainage valve.")
    cap_sys.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_sys.runs[0].italic = True
    cap_sys.runs[0].font.size = Pt(9.5)
    cap_sys.runs[0].font.color.rgb = MUTED

    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.add_run().add_picture(str(CMP_CHART), width=Inches(6.5))
    cap = doc.add_paragraph("Figure 2. Simulation comparison: Starter Buggy model vs. Solution (k = 0.04 overflow vs. k = 0.06 safe).")
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap.runs[0].italic = True
    cap.runs[0].font.size = Pt(9.5)
    cap.runs[0].font.color.rgb = MUTED

    add_h1(doc, "5. Computational Thinking (CT) Concept Mapping")
    add_styled_table(
        doc,
        ["CT Concept", "Weintrop / Kong Alignment", "Classroom Activity in This Module"],
        [
            ["Decomposition", "Breaking complex problem into sub-models", "Separate rainfall profile I(t), inflow conversion, Torricelli outflow, and iteration loop."],
            ["Abstraction", "Simplifying real-world terrain into parameters", "Represent urban hillside surge with C_runoff = 11.0 and 1D tank depth h(t)."],
            ["Algorithms", "Step-by-step discrete Euler simulation", "Implement minute-by-minute loop (Δt = 1 min) updating h over 60–120 minutes."],
            ["Pattern Recognition", "Comparing time-series trends across runs", "Contrast linear dry-down in Buggy model vs. curved √h decay and peak shift (t=30 vs t=45)."],
            ["Debugging", "Locating & fixing logic/physics errors", "Diagnose negative depth (-0.24 m) and false-safe peak (2.89 m) caused by constant outflow."],
            ["Evaluation", "Testing limits & model assumptions", "Calibrate k (0.04 vs 0.06) and critique omissions (tidal backpressure, variable rain noise)."],
        ],
        col_widths=[1.3, 2.1, 3.4],
    )

    add_h1(doc, "6. 60-Minute Lesson Plan (PRIMM + Use–Modify–Create)")
    add_styled_table(
        doc,
        ["Time", "Stage", "Teacher Actions", "Student Actions"],
        [
            ["0–8 min", "Engage & PREDICT", "Show HKO Black Rainstorm footage/alert (>70 mm/hr); introduce campus tank parameters.", "Read Starter code without running; complete Worksheet Part 1 predictions."],
            ["8–18 min", "RUN & Observe", "Guide students to open Stormwater_Tank_STARTER_buggy.ipynb in Colab and run.", "Record outputs (-0.24 m at 15 min, peak 2.89 m, -0.11 m at 120 min); spot anomalies."],
            ["18–30 min", "INVESTIGATE", "Facilitate Think-Pair-Share on why constant outflow = 0.04 fails and why depth turned negative.", "Trace Bug 1 (missing √h) and Bug 2 (missing max(0.0, ...)) in Part 3."],
            ["30–45 min", "MODIFY & Calibrate", "Circulate and scaffold TODO edits; demonstrate k = 0.04 vs k = 0.06 comparison.", "Fix update_depth(), uncover true 3.12 m overflow at k=0.04, calibrate k=0.06 (2.77 m safe)."],
            ["45–55 min", "CREATE / Extend", "Introduce extension challenge: track cumulative overflow volume or test prolonged peak.", "Modify script to log spilled volume when h > 3.0 m or test k = 0.05."],
            ["55–60 min", "EVALUATE & Debrief", "Synthesize CT takeaways and discuss model limitations (culvert backpressure).", "Complete Worksheet Part 6 reflection as exit ticket."],
        ],
        col_widths=[0.85, 1.35, 2.3, 2.3],
    )

    add_h1(doc, "7. Differentiation & Common Misconceptions")
    add_bullet(doc, "Support (Struggling Coders):", "Provide line-level hints in TODO comments (explicitly naming math.sqrt and max) and pair students for the Modify phase.")
    add_bullet(doc, "Extension (Fast Finishers):", "Compute total spilled water volume Σ max(0, h − 3.0) × A_tank in m³, or test a double-peak typhoon rainstorm.")
    add_bullet(doc, "Misconception 1 (Negative Depth Domain Error):", "Calling math.sqrt(h) when h < 0 raises ValueError in Python; remind students to use math.sqrt(max(h, 0.0)).")
    add_bullet(doc, "Misconception 2 ('Buggy Peak 2.89 m Means Safe'):", "Students often trust any simulation that runs without syntax errors. Emphasize how early negative depth (-0.24 m) offset the peak downward, creating a dangerous false-safe prediction.")

    add_h1(doc, "8. Complete Answer Key (Student Worksheet & Calibration)")
    add_styled_table(
        doc,
        ["Valve k", "Peak Depth (0–60m)", "Time of Peak", "Overflow (>3.0 m)?", "Depth at 60 min", "Depth at 120 min"],
        [
            [f"{r['k']:.2f}", f"{r['peak']:.2f} m", f"t = {r['t_peak']} min", "YES (OVERFLOW)" if r["overflow"] else "NO (SAFE)", f"{r['h60']:.2f} m", f"{r['h120']:.2f} m"]
            for r in CALIBRATION_ROWS
        ],
        col_widths=[0.85, 1.3, 1.05, 1.4, 1.1, 1.1],
    )
    add_bullet(doc, "Q1–Q2 (Predict):", "Peak rainfall occurs at 15–29 min (90 mm/hr); rain stops at 45 min. Constant outflow = 0.04 ignores hydrostatic pressure (Torricelli's Law).")
    add_bullet(doc, "Q3 (Run & Observe):", "Buggy outputs h(15) = -0.24 m, peak = 2.89 m at t = 45 min, h(120) = -0.11 m. Negative depth is physically impossible.")
    add_bullet(doc, "Q4 (Investigate):", "Bug 1: constant 0.04 ignores √h, under-draining at high depth and over-draining at low depth. Bug 2: missing max(0.0, ...) allows h < 0.")
    add_bullet(doc, "Q5 (Modify & False-Safe Comparison):", "With k = 0.04 fixed, peak reaches 3.12 m at t = 30 min (OVERFLOW by +0.12 m). Buggy underestimated peak as 2.89 m because it started from -0.24 m at t = 15.")
    k05_row = [r for r in CALIBRATION_ROWS if abs(r["k"] - 0.05) < 1e-6][0]
    k06_row = [r for r in CALIBRATION_ROWS if abs(r["k"] - 0.06) < 1e-6][0]
    add_bullet(
        doc,
        "Q6 (Calibrate):",
        f"From the calibration table above, k = 0.05 peaks at {k05_row['peak']:.2f} m ({'OVERFLOW' if k05_row['overflow'] else 'SAFE'}), while k = 0.06 peaks at {k06_row['peak']:.2f} m (SAFE with {H_MAX - k06_row['peak']:.2f} m margin). Thus k = 0.06 is the recommended safe valve setting.",
    )
    add_bullet(doc, "Q7 (Evaluate):", "Limitations include constant C_runoff = 11.0 assumption, uniform 1-minute rainfall steps, and ignoring downstream storm-drain backpressure.")

    add_h1(doc, "9. Formative Assessment Rubric / Checklist (PRIMM & CT)")
    add_styled_table(
        doc,
        ["Classroom Behaviour", "Developing (Needs Scaffolding)", "Proficient (Meets Expectations)", "Exemplary (Extends Understanding)"],
        [
            [
                "Predict\n(PRIMM Step 1)",
                "Guesses whether the tank overflows without referencing I(t) stages or constant outflow = 0.04.",
                "Identifies the 15–29 min peak (90 mm/hr) and explains why constant outflow misrepresents changing water pressure.",
                "Predicts both pre-peak negative depth distortion under light rain and how pressure-dependent outflow alters peak timing.",
            ],
            [
                "Debug\n(Investigate & Modify)",
                "Locates negative depth (-0.24 m) in output but needs line hints to write math.sqrt(max(h, 0.0)) and max(0.0, ...).",
                "Diagnoses both planted bugs accurately, repairs update_depth_fixed(), and passes all built-in self-test assertions.",
                "Explains mathematically why early negative depth (-0.24 m) created a false-safe 2.89 m peak and prevents ValueError domain bugs.",
            ],
            [
                "Calibrate\n(Parameter Sweep)",
                "Tests k = 0.04 and k = 0.06 only, with incomplete recording of peak timing or post-storm depth.",
                "Completes the k = 0.03 to 0.07 calibration table and recommends k = 0.06 (2.77 m peak, 0.23 m safety margin).",
                "Evaluates trade-offs between valve capacity, cost, and safety margin, and tests extended storm or spilled-volume tracking.",
            ],
            [
                "Evaluate\n(Exit Ticket & CT)",
                "States one generic limitation (e.g., weather changes) without connecting back to model parameters.",
                "Identifies two valid simplifications (constant C_runoff = 11.0, omitted culvert/tidal backpressure) and proposes refinements.",
                "Suggests concrete engineering upgrades (dynamic HKO radar inflow, downstream tidal head) and links critique to CT evaluation.",
            ],
        ],
        col_widths=[1.2, 1.85, 1.9, 1.85],
    )

    add_h1(doc, "10. References (APA 7th Edition)")
    refs = [
        "Drainage Services Department (DSD). (2018). Stormwater drainage manual (5th ed.). Government of the Hong Kong Special Administrative Region.",
        "Hong Kong Observatory (HKO). (2024). Rainstorm warning system. https://www.hko.gov.hk/en/wservice/warning/rainstor.htm",
        "Kong, S. C. (2016). A framework of curriculum design for computational thinking development in K-12 education. Journal of Computers in Education, 3(4), 377–394.",
        "Lee, I., Martin, F., Denner, J., Coulter, B., Allan, W., Erickson, J., Malyn-Smith, J., & Werner, L. (2011). Computational thinking for youth in practice. ACM Inroads, 2(1), 32–37.",
        "Sentance, S., Waite, J., & Kallia, M. (2019). Teaching computer programming with PRIMM: A sociocultural perspective. Computer Science Education, 29(2–3), 136–176.",
        "Weintrop, D., Beheshti, E., Horn, M., Orton, K., Jona, K., Trouille, L., & Wilensky, U. (2016). Defining computational thinking for mathematics and science classrooms. Journal of Science Education and Technology, 25(1), 127–147.",
    ]
    for rf in refs:
        p = doc.add_paragraph(rf)
        p.paragraph_format.left_indent = Inches(0.35)
        p.paragraph_format.first_line_indent = Inches(-0.35)
        p.paragraph_format.space_after = Pt(3)
        p.runs[0].font.size = Pt(9.5)

    doc.save(ARTIFACT_DIR / "Teacher_Notes_and_Lesson_Materials.docx")


# ---------------------------------------------------------------------------
# 4. Student_Worksheet.docx
# ---------------------------------------------------------------------------
def build_student_worksheet():
    doc = Document()
    style_doc_base(doc)

    add_doc_title(
        doc,
        "Student Worksheet: Can Our Retention Tank Handle a Black Rainstorm?",
        "Name: _______________________   Class: _________   Date: _____________",
    )

    add_callout(
        doc,
        "Engineering Mission Brief",
        "Hong Kong Observatory issues a Black Rainstorm Warning when rainfall exceeds 70 mm/hr. Our school's underground retention tank (base area A_tank = 80 m², overflow limit H_max = 3.0 m, initial water depth h₀ = 0.15 m) receives runoff from a 1200 m² courtyard plus surrounding hillside drains (C_runoff = 11.0). You will audit a buggy Python model, fix its physics, and calibrate the drainage valve k.",
        bg="F0FDFA",
        border="0D9488",
    )

    add_h1(doc, "Part 1: PREDICT (Do NOT run the code yet!)")
    add_bullet(doc, "Q1.", "Inspect rainfall_intensity(t) in Stormwater_Tank_STARTER_buggy.ipynb. During which minutes does the Black Rainstorm peak (90 mm/hr) occur, and when does rain stop?")
    doc.add_paragraph("Your answer: ____________________________________________________________________________")
    add_bullet(doc, "Q2.", "Look at update_depth(): it uses outflow = 0.04. In real life, does water drain at the same speed when the tank is nearly empty vs. nearly full? Predict what might go wrong.")
    doc.add_paragraph("Your prediction: _________________________________________________________________________")

    add_h1(doc, "Part 2: RUN & OBSERVE — Predict & Observation Data Table")
    p = doc.add_paragraph("First record your predictions in column 3, then run the Starter Notebook (Step 2) and your fixed models (Steps 4–5) to fill in observed water depths and overflow status:")
    add_styled_table(
        doc,
        ["t (min)", "Rain I(t)\n(mm/hr)", "My Prediction\n(Rise/Drop?)", "Buggy h (m)", "Fixed k=0.04\nh (m)", "Calibrated k=0.06\nh (m)", "Overflow?\n(Y/N)"],
        [
            ["0", "", "", "", "", "", ""],
            ["15", "", "", "", "", "", ""],
            ["30", "", "", "", "", "", ""],
            ["45", "", "", "", "", "", ""],
            ["60", "", "", "", "", "", ""],
            ["120", "", "", "", "", "", ""],
        ],
        col_widths=[0.65, 0.85, 1.1, 0.95, 1.15, 1.25, 0.85],
    )
    p2 = doc.add_paragraph("Summary Check from Buggy Model Output:")
    add_styled_table(
        doc,
        ["Metric", "Value from Buggy Model", "Does this make physical sense? (Yes/No & Why)"],
        [
            ["Depth at t = 15 min (after drizzle)", "", ""],
            ["Predicted Peak Depth & Time", "", ""],
            ["Predicted Overflow (> 3.0 m)?", "", ""],
            ["Depth at t = 120 min (post-storm)", "", ""],
        ],
        col_widths=[2.3, 1.7, 2.8],
    )

    add_h1(doc, "Part 3: INVESTIGATE (Find the 2 Bugs)")
    add_bullet(doc, "Q3.", "Why did water depth drop below 0.0 m at t = 15 min and t = 120 min? Which line of code failed to protect the physical lower bound?")
    doc.add_paragraph("Bug 2 diagnosis: _________________________________________________________________________")
    add_bullet(doc, "Q4.", "According to Torricelli's Law, outflow speed increases with the square root of depth: outflow = k × √h. Why did constant outflow = 0.04 distort the peak?")
    doc.add_paragraph("Bug 1 diagnosis: _________________________________________________________________________")

    add_h1(doc, "Part 4: MODIFY (Fix the Python Code)")
    p = doc.add_paragraph("Edit update_depth_fixed(h, rain_mm_hr, k=0.04) in Step 4 using math.sqrt(max(h, 0.0)) and max(0.0, ...). Run with k = 0.04.")
    add_bullet(doc, "Q5.", "Compare the fixed k = 0.04 peak depth against the Buggy peak (2.89 m). Why was the Buggy model dangerously misleading for campus flood safety?")
    doc.add_paragraph("Fixed k = 0.04 Peak Depth: ________ m at t = ______ min  |  Overflow? ________")
    doc.add_paragraph("Safety explanation: ______________________________________________________________________")

    add_h1(doc, "Part 5: CALIBRATE & CREATE")
    p = doc.add_paragraph("Test valve coefficients k = 0.03 to 0.07 in your fixed function and fill the calibration table:")
    add_styled_table(
        doc,
        ["Valve Coefficient k", "Peak Depth (m)", "Time of Peak (min)", "Overflow (> 3.0 m)?", "Depth at t = 120 min"],
        [[f"{kv:.2f}", "", "", "", ""] for kv in CALIBRATION_KS],
        col_widths=[1.4, 1.3, 1.4, 1.4, 1.3],
    )
    add_bullet(doc, "Q6.", "Which minimum k value from your table keeps the tank safe below 3.0 m, and what is its safety margin (3.0 − peak)?")
    doc.add_paragraph("Recommended k: ________   |   Peak depth: ________ m   |   Safety margin: ________ m")

    add_h1(doc, "Part 6: REFLECT & EVALUATE (Exit Ticket)")
    add_bullet(doc, "Q7a (Model Limitations):", "State two real-world drainage factors that our 1-D Python model simplified or omitted (for example, upstream hillside runoff or downstream harbour/culvert conditions).")
    doc.add_paragraph("1. _______________________________________________________________________________________")
    doc.add_paragraph("2. _______________________________________________________________________________________")
    add_bullet(doc, "Q7b (Engineering Improvement):", "If you were advising the school's facilities engineer after today's simulation, what single physical or code improvement would you add first, and why?")
    doc.add_paragraph("Improvement & reason: ___________________________________________________________________")

    doc.save(ARTIFACT_DIR / "Student_Worksheet.docx")


# ---------------------------------------------------------------------------
# 5. Descriptive_Paragraph.docx (150-300 words strict + AI Appendix)
# ---------------------------------------------------------------------------
DESCRIPTIVE_PARAGRAPH_TEXT = (
    "This teaching module engages Hong Kong Secondary 3–4 students (ages 14–16) in computational "
    "scientific modelling through a pressing local engineering problem: evaluating whether a school’s "
    "underground retention tank can withstand a 60-minute Hong Kong Black Rainstorm without overflowing. "
    "Designed for a single 60-minute Integrated Science, Mathematics, and ICT lesson, the package "
    "includes two Google Colab Python notebooks (a deliberately flawed starter notebook and a calibrated "
    "solution), comprehensive teacher notes with a formative assessment rubric, and a printable student "
    "worksheet. Following the PRIMM sequence (Sentance et al., 2019) alongside Use–Modify–Create "
    "(Lee et al., 2011), learners first predict drainage behaviour from code before running the starter "
    "simulation to uncover two planted physics bugs: a constant outflow rate ignoring Torricelli’s Law "
    "and a missing non-negative depth boundary. Those errors generate physically impossible negative "
    "water levels (-0.24 m during early drizzle and -0.11 m post-storm) and a dangerously deceptive "
    "peak of 2.89 m that masks flood risk. Once students repair the code using square-root pressure "
    "drainage and a zero floor, the true k = 0.04 trajectory overflows at 3.12 m, motivating systematic "
    "valve calibration to k = 0.06 (peaking safely at 2.77 m). Grounded in Weintrop et al.’s (2016) "
    "CT-in-STEM taxonomy and Kong’s (2016) curriculum framework, the module cultivates decomposition, "
    "abstraction, algorithmic iteration, debugging, and critical evaluation. Python in Colab was selected "
    "over block-based environments or spreadsheets because algebraic syntax and immediate Matplotlib plots "
    "mirror authentic engineering workflows. Finally, students critique model assumptions, including "
    "constant hillside runoff concentration and omitted downstream culvert backpressure."
)

AI_APPENDIX_HEADERS = ["Stage", "AI Tool", "Prompt / Iteration", "Critical Evaluation & Human Revision"]
AI_APPENDIX_ROWS = [
    [
        "1. Physical Runoff Calibration",
        "LLM Assistant + Python",
        "Prompted for a realistic HK campus stormwater tank model (A_catch = 1200 m², A_tank = 80 m², H_max = 3.0 m, I_peak = 90 mm/hr) distinct from cooling/logistic exemplars.",
        "Found pure roof inflow (0.0225 m/min) never approached overflow; calibrated upstream hillside concentration to C_runoff = 11.0 in Python so k = 0.04 overflows (3.12 m) and k = 0.06 stays safe (2.77 m).",
    ],
    [
        "2. 120-Min Recovery & Bug Design",
        "LLM Assistant + Python",
        "Iterated on update_depth() flaws and extended simulation horizon from 60 min to 120 min to test post-storm drainage behaviour.",
        "Verified that constant outflow = 0.04 without max(0.0, ...) exposes negative depths both during light drizzle (-0.24 m at t=15) and post-storm recovery (-0.11 m at t=120), while creating a false-safe 2.89 m peak.",
    ],
    [
        "3. Classroom Assets & Quality Audit",
        "LLM + Pillow / python-docx",
        "Generated system schematic, pre-populated notebook outputs with self-test assertions, formative rubric, printable worksheet data table, slides, and 3-min script.",
        "Checked all numbers across notebooks, charts, slides, and answer keys; pruned verbose wording to hit 240–275 words in the descriptive paragraph and 265–290 spoken words in the demo script.",
    ],
]


def count_words(text: str) -> int:
    return len(text.split())


def build_descriptive_paragraph():
    wc = count_words(DESCRIPTIVE_PARAGRAPH_TEXT)
    assert 240 <= wc <= 275, f"Descriptive paragraph word count {wc} outside 240-275!"

    doc = Document()
    style_doc_base(doc)

    add_doc_title(
        doc,
        "INT6064 Individual Teaching Module — Descriptive Paragraph",
        "Student Name: [Your Name]   |   Student ID: [Your Student ID]   |   Dr. Fridolin Ting (Sem 1, 2026–27)",
    )

    add_h1(doc, f"Descriptive Paragraph (Word Count: {wc} words)")
    p = doc.add_paragraph(DESCRIPTIVE_PARAGRAPH_TEXT)
    p.paragraph_format.line_spacing = 1.25
    p.paragraph_format.space_after = Pt(10)

    add_h1(doc, "Appendix: Generative AI Process Documentation")
    p_note = doc.add_paragraph()
    r_n = p_note.add_run("Note: This appendix documents AI-assisted design and is excluded from the 150–300 word descriptive paragraph limit above.")
    r_n.italic = True
    r_n.font.color.rgb = MUTED

    add_styled_table(
        doc,
        AI_APPENDIX_HEADERS,
        AI_APPENDIX_ROWS,
        col_widths=[1.25, 1.0, 2.25, 2.3],
    )

    doc.save(ARTIFACT_DIR / "Descriptive_Paragraph.docx")
    return wc


# ---------------------------------------------------------------------------
# 6. PowerPoint Slides (2_Slides\Stormwater_Tank_Lesson_Plan_Slides.pptx)
# ---------------------------------------------------------------------------
P_NAVY = PptRGB(15, 35, 66)
P_TEAL = PptRGB(13, 148, 136)
P_AMBER = PptRGB(217, 119, 6)
P_CRIMSON = PptRGB(210, 40, 55)
P_SLATE = PptRGB(51, 65, 85)
P_LIGHT = PptRGB(241, 245, 249)
P_WHITE = PptRGB(255, 255, 255)


def add_header(slide, title_text, tag_text):
    # Top accent bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0), PptInches(0), PptInches(13.333), PptInches(0.95))
    bar.fill.solid()
    bar.fill.fore_color.rgb = P_NAVY
    bar.line.fill.background()

    tb = slide.shapes.add_textbox(PptInches(0.55), PptInches(0.16), PptInches(9.8), PptInches(0.65))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title_text
    r.font.size = PptPt(24)
    r.font.bold = True
    r.font.color.rgb = P_WHITE

    tag = slide.shapes.add_textbox(PptInches(10.2), PptInches(0.28), PptInches(2.6), PptInches(0.4))
    tf2 = tag.text_frame
    p2 = tf2.paragraphs[0]
    p2.alignment = PP_ALIGN.RIGHT
    r2 = p2.add_run()
    r2.text = tag_text
    r2.font.size = PptPt(12)
    r2.font.bold = True
    r2.font.color.rgb = PptRGB(94, 234, 212)


def add_footer(slide, page_num: int):
    tb = slide.shapes.add_textbox(PptInches(0.55), PptInches(7.05), PptInches(12.2), PptInches(0.32))
    tf = tb.text_frame
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = f"INT6064 Individual Teaching Module  |  HK Black Rainstorm Tank Modelling (S3–S4)  |  Slide {page_num}/11"
    r.font.size = PptPt(10)
    r.font.color.rgb = PptRGB(110, 125, 145)


def add_card(slide, left, top, width, height, title, bullets, bg=P_LIGHT, accent=P_TEAL, title_size=15, body_size=12.5):
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(left), PptInches(top), PptInches(width), PptInches(height))
    box.fill.solid()
    box.fill.fore_color.rgb = bg
    box.line.color.rgb = accent
    box.line.width = PptPt(1.5)

    tb = slide.shapes.add_textbox(PptInches(left + 0.18), PptInches(top + 0.12), PptInches(width - 0.36), PptInches(height - 0.22))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    r0 = p0.add_run()
    r0.text = title
    r0.font.size = PptPt(title_size)
    r0.font.bold = True
    r0.font.color.rgb = P_NAVY
    p0.space_after = PptPt(6)

    for b in bullets:
        p = tf.add_paragraph()
        p.space_after = PptPt(4)
        r = p.add_run()
        r.text = "• " + b
        r.font.size = PptPt(body_size)
        r.font.color.rgb = P_SLATE


def build_slides():
    prs = Presentation()
    prs.slide_width = PptInches(13.333)
    prs.slide_height = PptInches(7.5)
    blank = prs.slide_layouts[6]

    # Slide 1: Title
    s1 = prs.slides.add_slide(blank)
    bg = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0), PptInches(0), PptInches(13.333), PptInches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = P_NAVY
    bg.line.fill.background()

    stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, PptInches(0), PptInches(5.6), PptInches(13.333), PptInches(0.12))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = P_TEAL
    stripe.line.fill.background()

    tb = s1.shapes.add_textbox(PptInches(0.9), PptInches(1.5), PptInches(11.5), PptInches(3.6))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = "Can Our Retention Tank Handle a Black Rainstorm?"
    r.font.size = PptPt(40)
    r.font.bold = True
    r.font.color.rgb = P_WHITE
    p.space_after = PptPt(14)

    p2 = tf.add_paragraph()
    r2 = p2.add_run()
    r2.text = "Modelling Stormwater Drainage in Hong Kong — A 60-Minute Python & PRIMM Lesson Module"
    r2.font.size = PptPt(21)
    r2.font.color.rgb = PptRGB(94, 234, 212)
    p2.space_after = PptPt(18)

    p3 = tf.add_paragraph()
    r3 = p3.add_run()
    r3.text = "Target: HK Secondary 3–4 (Ages 14–16)  |  Integrated Science / Mathematics / ICT\nCourse: EdUHK INT6064 (Sem 1, 2026–27) — Dr. Fridolin Ting\nPresenter: [Your Name]  |  Student ID: [Your Student ID]"
    r3.font.size = PptPt(15)
    r3.font.color.rgb = PptRGB(203, 213, 225)

    # Slide 2: Local Context & Physical System Schematic
    s2 = prs.slides.add_slide(blank)
    add_header(s2, "1. Authentic Hong Kong Context & Physical Tank System", "CONTEXT")
    add_card(
        s2, 0.55, 1.2, 4.95, 2.55,
        "Hong Kong Black Rainstorm Challenge",
        [
            "HKO Black Rainstorm: rainfall > 70 mm/hr.",
            "Sloped urban campuses face sudden runoff surges.",
            "Goal: Prevent underground tank overflow (h <= 3.0 m) via valve calibration.",
        ],
        accent=P_TEAL,
        title_size=14,
        body_size=12,
    )
    add_card(
        s2, 0.55, 3.9, 4.95, 2.95,
        "Key Model Parameters & Rainfall I(t)",
        [
            "Catchment A_catch = 1200 m², slope C_runoff = 11.0.",
            "Tank base A_tank = 80 m², H_max = 3.0 m, h₀ = 0.15 m.",
            "0–14m: 5 mm/hr  |  15–29m: 90 mm/hr (Black Rain).",
            "30–44m: 15 mm/hr  |  45–120m: 0 mm/hr (dt = 1 min).",
        ],
        accent=P_AMBER,
        title_size=14,
        body_size=12,
    )
    s2.shapes.add_picture(str(SYS_DIAGRAM), PptInches(5.72), PptInches(1.2), width=PptInches(7.05))
    add_card(
        s2, 5.72, 5.32, 7.05, 1.53,
        "Engineering Decision Question",
        [
            "With Torricelli bottom drainage Q_out = k·√h, which valve setting k keeps peak depth safely below 3.0 m during a 60-min storm and drains cleanly over 120 min?",
        ],
        bg=PptRGB(239, 246, 255),
        accent=P_NAVY,
        title_size=13.5,
        body_size=12,
    )
    add_footer(s2, 2)

    # Slide 3: Target Learners & ILOs
    s3 = prs.slides.add_slide(blank)
    add_header(s3, "2. Target Learners & Intended Learning Outcomes", "PEDAGOGY")
    add_card(
        s3, 0.55, 1.25, 12.2, 1.35,
        "Learner Profile: Hong Kong Secondary 3–4 (Ages 14–16)",
        [
            "Prior knowledge: Basic Python loops/conditionals, square roots, volume = area × depth. Duration: Single 60-minute STEM/ICT period.",
        ],
        bg=PptRGB(240, 253, 250),
        accent=P_TEAL,
    )
    cards = [
        ("ILO1: Physics & Fluid Mechanics", ["Apply Torricelli's Law (Q_out = k·√h) to explain why drainage rate depends on water depth."], P_NAVY),
        ("ILO2: Mathematical Modelling", ["Convert piecewise rainfall I(t) and Δt = 1 min into an iterative mass-balance update."], P_TEAL),
        ("ILO3: Debugging & Verification", ["Diagnose impossible negative depth (-0.24 m) and false-safe peak distortion (2.89 m)."], P_AMBER),
        ("ILO4: Calibration & Evaluation", ["Calibrate k (0.04 vs 0.06) to prevent overflow and critique 1D model assumptions."], P_CRIMSON),
    ]
    for i, (ct, cb, ac) in enumerate(cards):
        col = i % 2
        row = i // 2
        add_card(s3, 0.55 + col * 6.2, 2.85 + row * 1.95, 6.0, 1.75, ct, cb, accent=ac, body_size=13.5)
    add_footer(s3, 3)

    # Slide 4: Platform Rationale
    s4 = prs.slides.add_slide(blank)
    add_header(s4, "3. Platform Rationale: Why Python + Google Colab?", "PLATFORM")
    add_card(
        s4, 0.55, 1.3, 4.0, 5.4,
        "Python / Colab (Chosen)",
        [
            "Direct STEM syntax: math.sqrt(max(h, 0.0)) mirrors algebra.",
            "Zero installation: runs instantly in school browsers.",
            "Matplotlib plots reveal physics bugs (negative depth, peak shift).",
            "Scales to parameter sweeps (k = 0.03..0.07).",
        ],
        bg=PptRGB(240, 253, 250),
        accent=P_TEAL,
        body_size=13,
    )
    add_card(
        s4, 4.75, 1.3, 3.9, 5.4,
        "vs. Block Coding (Scratch)",
        [
            "Block snapping slows down multi-equation STEM modelling.",
            "No native scientific plotting or clean array slicing.",
            "Less authentic for S3–S4 Physics & ICT transition.",
        ],
        accent=P_SLATE,
        body_size=13,
    )
    add_card(
        s4, 8.85, 1.3, 3.9, 5.4,
        "vs. Spreadsheets (Excel)",
        [
            "Formulas hide algorithmic control flow and function modularity.",
            "Harder to teach explicit debugging (PRIMM Investigate).",
            "Colab combines narrative Markdown + executable code cells.",
        ],
        accent=P_SLATE,
        body_size=13,
    )
    add_footer(s4, 4)

    # Slide 5: Mathematical Model & Intentional Bugs
    s5 = prs.slides.add_slide(blank)
    add_header(s5, "4. Mathematical Model & Deliberate Starter Bugs", "STEM MODEL")
    add_card(
        s5, 0.55, 1.25, 12.2, 1.65,
        "Mass-Balance Equation (Δt = 1 min)",
        [
            "Inflow depth rise: Δh_in(t) = C_runoff × (A_catch / A_tank) × (I(t) / 60000) × Δt   [Peak at 90 mm/hr ≈ 0.2475 m/min]",
            "Next depth: h(t + 1) = h(t) + Δh_in(t) − outflow(t)",
        ],
        bg=PptRGB(239, 246, 255),
        accent=P_NAVY,
        body_size=13.5,
    )
    add_card(
        s5, 0.55, 3.15, 5.95, 3.65,
        "Starter Bug 1 & Bug 2 (Deliberate Flaws)",
        [
            "Bug 1 (Constant Outflow): Uses outflow = 0.04 m/min regardless of water depth, ignoring Torricelli's Law.",
            "Bug 2 (Missing Floor Guard): No max(0.0, ...) constraint.",
            "Consequence 1: Negative depth (-0.24 m at t=15; -0.11 m at t=120).",
            "Consequence 2: False-safe peak 2.89 m (< 3.0 m) hides real flood risk!",
        ],
        bg=PptRGB(255, 247, 237),
        accent=P_AMBER,
        body_size=13,
    )
    add_card(
        s5, 6.75, 3.15, 6.0, 3.65,
        "Fixed Torricelli Physics Model",
        [
            "Torricelli's Law: outflow = k × √(max(h, 0.0)) × Δt.",
            "Physical boundary: h_next = max(0.0, h + Δh_in − outflow).",
            "At k = 0.04: Peak = 3.12 m at t = 30 min → OVERFLOW (+0.12 m)!",
            "At k = 0.06: Peak = 2.77 m at t = 30 min → SAFE (0.23 m margin).",
        ],
        bg=PptRGB(240, 253, 250),
        accent=P_TEAL,
        body_size=13,
    )
    add_footer(s5, 5)

    # Slide 6: Code Comparison
    s6 = prs.slides.add_slide(blank)
    add_header(s6, "5. Code Walkthrough: Starter (Buggy) vs. Solution", "DEBUGGING")
    code_buggy = (
        "# Stormwater_Tank_STARTER_buggy.ipynb\n"
        "def update_depth(h, rain_mm_hr):\n"
        "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) \\\n"
        "            * (rain_mm_hr / 60000.0) * DT\n\n"
        "    # BUG 1: Constant drainage ignores sqrt(h)\n"
        "    outflow = 0.04 * DT\n\n"
        "    # BUG 2: No max(0.0, ...) lower guard\n"
        "    new_h = h + dh_in - outflow\n"
        "    return new_h"
    )
    code_sol = (
        "# Stormwater_Tank_SOLUTION.ipynb\n"
        "def update_depth(h, rain_mm_hr, k=0.04):\n"
        "    dh_in = C_RUNOFF * (A_CATCH / A_TANK) \\\n"
        "            * (rain_mm_hr / 60000.0) * DT\n\n"
        "    # FIX 1: Torricelli's Law drainage\n"
        "    outflow = k * math.sqrt(max(h, 0.0)) * DT\n\n"
        "    # FIX 2: Non-negative physical boundary\n"
        "    new_h = max(0.0, h + dh_in - outflow)\n"
        "    return new_h"
    )
    for idx, (left, title, code_str, border_c) in enumerate([
        (0.55, "Starter Buggy Function", code_buggy, P_AMBER),
        (6.8, "Fixed Solution Function", code_sol, P_TEAL),
    ]):
        box = s6.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(left), PptInches(1.3), PptInches(5.95), PptInches(5.3))
        box.fill.solid()
        box.fill.fore_color.rgb = PptRGB(24, 33, 47)
        box.line.color.rgb = border_c
        box.line.width = PptPt(2)
        tb = s6.shapes.add_textbox(PptInches(left + 0.22), PptInches(1.48), PptInches(5.5), PptInches(4.9))
        tf = tb.text_frame
        tf.word_wrap = True
        p0 = tf.paragraphs[0]
        r0 = p0.add_run()
        r0.text = title
        r0.font.size = PptPt(16)
        r0.font.bold = True
        r0.font.color.rgb = PptRGB(94, 234, 212) if idx == 1 else PptRGB(251, 191, 36)
        p0.space_after = PptPt(10)
        p1 = tf.add_paragraph()
        r1 = p1.add_run()
        r1.text = code_str
        r1.font.name = "Consolas"
        r1.font.size = PptPt(13)
        r1.font.color.rgb = PptRGB(226, 232, 240)
    add_footer(s6, 6)

    # Slide 7: Simulation Evidence Chart
    s7 = prs.slides.add_slide(blank)
    add_header(s7, "6. Simulation Evidence: Buggy vs. Torricelli Solution", "EVIDENCE")
    s7.shapes.add_picture(str(CMP_CHART), PptInches(0.5), PptInches(1.12), width=PptInches(12.3))
    add_footer(s7, 7)

    # Slide 8: Valve Calibration Experiment
    s8 = prs.slides.add_slide(blank)
    add_header(s8, "7. Valve Calibration Experiment (k = 0.03 to 0.07)", "CALIBRATION")
    s8.shapes.add_picture(str(CAL_CHART), PptInches(0.55), PptInches(1.15), width=PptInches(8.55))
    cal_lines = [
        f"k={r['k']:.2f}: Peak {r['peak']:.2f}m ({'OVERFLOW' if r['overflow'] else 'SAFE'})"
        for r in CALIBRATION_ROWS
    ]
    cal_lines.append("Design Recommendation: k = 0.06 gives 2.77 m peak (0.23 m safety margin below 3.0 m).")
    add_card(
        s8, 9.3, 1.25, 3.55, 5.35,
        "Calibration Results",
        cal_lines,
        bg=PptRGB(240, 253, 250),
        accent=P_TEAL,
        body_size=12.5,
    )
    add_footer(s8, 8)

    # Slide 9: 60-Min PRIMM Lesson Flow
    s9 = prs.slides.add_slide(blank)
    add_header(s9, "8. 60-Minute Classroom Flow (PRIMM + Use–Modify–Create)", "LESSON FLOW")
    steps = [
        ("0–8m\nPREDICT", "Introduce HKO Black Rainstorm; read Starter code and predict tank behaviour.", P_NAVY),
        ("8–18m\nRUN", "Run Colab Starter notebook; observe -0.24 m depth and 2.89 m peak.", P_TEAL),
        ("18–30m\nINVESTIGATE", "Pair-debug Bug 1 (constant 0.04) and Bug 2 (missing max(0.0, ...)).", P_AMBER),
        ("30–45m\nMODIFY", "Implement Torricelli's Law; see k=0.04 overflow (3.12 m); calibrate k=0.06.", P_CRIMSON),
        ("45–60m\nCREATE/EVAL", "Track overflow volume; evaluate limitations (runoff C, tidal backpressure).", P_TEAL),
    ]
    for i, (st, sb, col) in enumerate(steps):
        add_card(s9, 0.5 + i * 2.5, 1.6, 2.35, 4.7, st, [sb], accent=col, title_size=15, body_size=13)
    add_footer(s9, 9)

    # Slide 10: CT Mapping & Differentiation
    s10 = prs.slides.add_slide(blank)
    add_header(s10, "9. Computational Thinking (CT) Mapping & Differentiation", "CT & EQUITY")
    add_card(
        s10, 0.55, 1.25, 7.3, 5.5,
        "CT Integration (Weintrop et al., 2016; Kong, 2016)",
        [
            "Decomposition: Separate rainfall I(t), inflow, Torricelli outflow, loop.",
            "Abstraction: Parameterize hillside surge via C_runoff = 11.0.",
            "Algorithms: Discrete Δt = 1 min Euler iteration over 60–120 min.",
            "Pattern Recognition: Linear drop vs. curved √h decay & peak timing.",
            "Debugging: Catch negative depth (-0.24 m) & false-safe peak (2.89 m).",
            "Evaluation: Calibrate k = 0.06 and critique real-world omissions.",
        ],
        bg=PptRGB(239, 246, 255),
        accent=P_NAVY,
        body_size=13,
    )
    add_card(
        s10, 8.05, 1.25, 4.7, 2.6,
        "Support (Struggling Coders)",
        [
            "Scaffolded # TODO line hints in Starter notebook.",
            "Pre-written plotting & summary code so focus stays on physics logic.",
        ],
        bg=PptRGB(240, 253, 250),
        accent=P_TEAL,
        body_size=12.5,
    )
    add_card(
        s10, 8.05, 4.05, 4.7, 2.7,
        "Extension (Fast Finishers)",
        [
            "Track cumulative spilled volume (m³) whenever h > 3.0 m.",
            "Test double-peak typhoon storm profiles.",
        ],
        bg=PptRGB(255, 247, 237),
        accent=P_AMBER,
        body_size=12.5,
    )
    add_footer(s10, 10)

    # Slide 11: Assessment, 3-Min Video Plan & References
    s11 = prs.slides.add_slide(blank)
    add_header(s11, "10. Assessment, 3-Minute Demo Plan & References", "WRAP-UP")
    add_card(
        s11, 0.55, 1.25, 5.9, 2.65,
        "Formative Assessment Rubric & Checkpoints",
        [
            "Worksheet Data Table & Q1–Q4: Predict & Bug Diagnosis.",
            "Notebook Self-Test Assertions: Torricelli fix & k = 0.06 calibration.",
            "Teacher Rubric (Developing–Exemplary) + Exit Ticket Q7a–Q7b.",
        ],
        accent=P_TEAL,
        body_size=12,
    )
    add_card(
        s11, 0.55, 4.1, 5.9, 2.7,
        "3-Minute Video Walkthrough Plan",
        [
            "0:00–0:30: HK Black Rainstorm hook & tank parameters.",
            "0:30–1:05: Pedagogy (PRIMM) & Python/Colab rationale.",
            "1:05–2:35: Live demo of Buggy (-0.24 m, 2.89 m) vs Solution (3.12 m vs 2.77 m).",
            "2:35–3:00: CT skills & limitations.",
        ],
        accent=P_AMBER,
        body_size=12,
    )
    add_card(
        s11, 6.7, 1.25, 6.05, 5.55,
        "Key References (APA 7th)",
        [
            "DSD (2018). Stormwater Drainage Manual (5th ed.). HKSAR.",
            "HKO (2024). Rainstorm Warning System.",
            "Kong, S. C. (2016). CT curriculum framework. J. Comput. Educ., 3(4), 377–394.",
            "Lee, I., et al. (2011). CT for youth in practice. ACM Inroads, 2(1), 32–37.",
            "Sentance, S., et al. (2019). Teaching programming with PRIMM. CSE, 29(2–3).",
            "Weintrop, D., et al. (2016). Defining CT for math & science. JSET, 25(1).",
        ],
        bg=P_LIGHT,
        accent=P_NAVY,
        body_size=12,
    )
    add_footer(s11, 11)

    prs.save(SLIDES_DIR / "Stormwater_Tank_Lesson_Plan_Slides.pptx")


# ---------------------------------------------------------------------------
# 7. Video_Script_and_Shot_List.docx
# ---------------------------------------------------------------------------
def build_video_script():
    doc = Document()
    style_doc_base(doc)

    add_doc_title(
        doc,
        "3-Minute Teaching Demonstration Script & Shot List",
        "INT6064 Individual Teaching Module  |  Target Duration: 2:30–2:50 (265–290 spoken words)",
    )

    shots = [
        (
            "0:00 – 0:30",
            "[SLIDE 1–2]",
            "[SLIDE 1–2] Show Title & System Diagram on Slide 2; point to catchment (1200 m²), tank (80 m²), and H_max (3.0 m).",
            "Hello! When the Hong Kong Observatory issues a Black Rainstorm Warning above 70 millimetres per hour, can a school’s underground retention tank prevent campus flooding? In this 60-minute Secondary 3 to 4 STEM lesson, students model a 1200-square-metre catchment draining into an 80-square-metre tank with a 3-metre safe overflow limit, as illustrated in our physical system diagram.",
        ),
        (
            "0:30 – 1:05",
            "[SLIDE 3–4 & 9]",
            "[SLIDE 3–4 & 9] Walk through ILOs, PRIMM flow (Slide 9), and Python/Google Colab rationale (Slide 4).",
            "The module integrates PRIMM—Predict, Run, Investigate, Modify, and Make—with Use–Modify–Create. I chose Python in Google Colab over block coding or spreadsheets because students need zero installation, scientific expressions mirror secondary physics equations, and Matplotlib plots immediately expose modelling flaws while building decomposition, abstraction, algorithmic thinking, debugging, and evaluation skills.",
        ),
        (
            "1:05 – 1:55",
            "[SLIDE 5–6] ->\n[COLAB DEMO: STARTER]",
            "[SLIDE 5–6] -> [COLAB DEMO] Switch to STARTER_buggy.ipynb; highlight pre-rendered Step 2 plot (-0.24 m, 2.89 m, -0.11 m) and update_depth bugs.",
            "Let’s switch to the starter notebook in Colab. After predicting drainage behaviour from the code, students run the simulation and spot two alarming anomalies: during early drizzle, tank depth drops to -0.24 metres, and by 120 minutes post-storm it plunges to -0.11 metres. Worse still, it predicts a peak of 2.89 metres—falsely looking safe! In the Investigate stage, learners trace two planted bugs inside update_depth: a constant outflow of 0.04 ignoring Torricelli’s Law, and a missing non-negative lower guard.",
        ),
        (
            "1:55 – 2:35",
            "[SLIDE 7–8] ->\n[COLAB DEMO: SOLUTION]",
            "[SLIDE 7–8] -> [COLAB DEMO] Run Step 5 self-test assertions, then open SOLUTION.ipynb comparing k=0.04 (3.12 m) vs k=0.06 (2.77 m).",
            "During Modify, students implement Torricelli’s square-root drainage and a zero boundary, then verify their fix with the built-in self-test assertions. Running the corrected model at k = 0.04 reveals the tank actually overflows at 3.12 metres! Students then run a valve calibration sweep across k values; increasing k to 0.06 lowers the peak to 2.77 metres, safely protecting the campus.",
        ),
        (
            "2:35 – 3:00",
            "[SLIDE 10–11]",
            "[SLIDE 10–11] Wrap up with CT mapping, formative assessment rubric, and real-world model limitations.",
            "Finally, students evaluate model limitations, such as constant hillside runoff and omitted downstream culvert backpressure. By debugging real physics in Python, learners experience computational thinking as authentic engineering inquiry. Thank you!",
        ),
    ]

    spoken_words = sum(len(s[3].split()) for s in shots)
    assert 265 <= spoken_words <= 290, f"Video narration word count {spoken_words} outside 265-290!"
    add_callout(
        doc,
        f"Narration Word Count Check: {spoken_words} words",
        "At a natural instructional pace (~100–110 words/minute plus brief pauses for slide/Colab transitions), this script finishes cleanly around 2 minutes 35 seconds to 2 minutes 50 seconds.",
        bg="F0FDFA",
        border="0D9488",
    )

    add_styled_table(
        doc,
        ["Time", "Screen Tag", "Action / Screen-Switching Cue", "Spoken Narration (Exact Script)"],
        shots,
        col_widths=[0.9, 1.2, 1.65, 3.05],
    )

    doc.save(VIDEO_DIR / "Video_Script_and_Shot_List.docx")
    return spoken_words


# ---------------------------------------------------------------------------
# 8. Moodle_Submission_Template.docx
# ---------------------------------------------------------------------------
def build_moodle_template(desc_wc: int):
    doc = Document()
    style_doc_base(doc)

    add_doc_title(
        doc,
        "INT6064 Individual Teaching Module (50%) — Moodle Submission",
        "The Education University of Hong Kong  |  Sem 1, 2026–27  |  Dr. Fridolin Ting",
    )

    add_h1(doc, "Submission Details (Replace Bracketed Fields Before Uploading)")
    add_styled_table(
        doc,
        ["Item", "Required Information"],
        [
            ["1. Name", "[Your Name]"],
            ["2. Student ID", "[Your Student ID]"],
            ["3. (a) Video Recording URL (≤ 3 min)", "[Paste Zoom / Panopto / Google Drive Video URL here]"],
            ["3. (b) Passcode (if applicable)", "[Paste passcode or write N/A]"],
            ["4. PowerPoint File Link", "[Paste shareable link to Stormwater_Tank_Lesson_Plan_Slides.pptx]"],
            ["5. Shareable Link to Codebase & Materials", "[Paste shareable folder link containing 1_Artifact/, 2_Slides/, 3_Video/]"],
        ],
        col_widths=[2.4, 4.4],
    )

    add_h1(doc, f"Descriptive Paragraph ({desc_wc} words)")
    p = doc.add_paragraph(DESCRIPTIVE_PARAGRAPH_TEXT)
    p.paragraph_format.line_spacing = 1.2

    add_h1(doc, "Appendix: Generative AI Process Documentation (Excluded from 150–300 Word Limit)")
    add_styled_table(
        doc,
        AI_APPENDIX_HEADERS,
        AI_APPENDIX_ROWS,
        col_widths=[1.25, 1.0, 2.25, 2.3],
    )

    doc.save(BASE_DIR / "Moodle_Submission_Template.docx")


# ---------------------------------------------------------------------------
# 9. README_使用与提交清单.md
# ---------------------------------------------------------------------------
def build_readme(desc_wc: int, video_wc: int):
    content = f"""# INT6064 个人作业（独立版本）— 使用与提交清单

> **选题**：*Can Our Retention Tank Handle a Black Rainstorm? Modelling Stormwater Drainage in Hong Kong*（香港黑雨蓄水池排水建模）  
> **适用学段**：香港中三至中四（S3–S4, 14–16 岁）综合科学 / 数学 / ICT（60 分钟单节课堂）

---

## 一、文件清单与用途

| 序号 | 文件路径 | 用途说明 |
|---|---|---|
| 1 | `1_Artifact/Stormwater_Tank_STARTER_buggy.ipynb` | PRIMM 课堂起手 Notebook（含 2 个故意内置的物理/边界 bug、预置运行输出与图像、末尾学生自测断言单元） |
| 2 | `1_Artifact/Stormwater_Tank_SOLUTION.ipynb` | 完整解答与校准 Notebook（预置数据表输出与对比/校准高清图，对比 `k=0.04` 溢流 3.12m vs `k=0.06` 安全 2.77m） |
| 3 | `1_Artifact/Teacher_Notes_and_Lesson_Materials.docx` | 完整英文教案（含物理系统示意图、60 分钟流程、CT 映射表、Formative Assessment Rubric、Answer Key、APA 文献） |
| 4 | `1_Artifact/Student_Worksheet.docx` | 学生课堂工作纸（含可打印填写的 Predict & Observation Data Table、校准表与反思引导题） |
| 5 | `1_Artifact/Descriptive_Paragraph.docx` | 提交用英文描述段落（正文 **{desc_wc} 词**，严格在 240–275 词内）+ 结构化 GenAI 过程附录 |
| 6 | `2_Slides/Stormwater_Tank_Lesson_Plan_Slides.pptx` | 11 页 16:9 英文教学展示 PPT（已嵌入物理系统示意图、模拟对比图与 `k` 参数校准图） |
| 7 | `3_Video/Video_Script_and_Shot_List.docx` | 3 分钟教学演示英文逐字稿与分镜表（口播 **{video_wc} 词**，含 `[SLIDE X]` / `[COLAB DEMO]` 切换提示） |
| 8 | `Moodle_Submission_Template.docx` | 对齐 Moodle 提交格式的 Word 汇总模板（同步更新描述段落与结构化 GenAI 附录表） |
| 9 | `README_使用与提交清单.md` | 本使用与提交说明 |

---

## 二、提交前必须由你替换的 3 项信息

1. **个人姓名与学号**  
   在以下 3 个文件中将 `[Your Name]` 和 `[Your Student ID]` 替换为你的真实姓名与学号：  
   - `1_Artifact/Descriptive_Paragraph.docx`  
   - `2_Slides/Stormwater_Tank_Lesson_Plan_Slides.pptx`（第 1 页封面）  
   - `Moodle_Submission_Template.docx`  

2. **3 分钟教学演示录屏链接与密码**  
   对照 `3_Video/Video_Script_and_Shot_List.docx` 边演示 PPT 和 Google Colab Notebook 边录制（控制在 3 分钟内），上传 Zoom 云端 / Panopto / Google Drive 后，将 URL 与密码填入 `Moodle_Submission_Template.docx` 第 3 项。

3. **网盘分享链接（开启“任何知道链接者可查看”）**  
   将整个 `1_Artifact/`、`2_Slides/`、`3_Video/` 上传至 Google Drive 或 OneDrive，并将 PPT 链接与总文件夹分享链接填入 `Moodle_Submission_Template.docx` 第 4、5 项，最后导出或直接上传该 `.docx` 至 Moodle。

---

## 三、Google Colab 与预览提示

1. 在 Google Drive / GitHub 中直接打开 `.ipynb` 即可看到预置的数据输出表与高清对比图。  
2. 打开 [Google Colab](https://colab.research.google.com/) → `File` → `Upload notebook`，运行 `STARTER_buggy.ipynb` 修复 `TODO` 后，运行末尾自测断言单元即可一键验证调试是否成功。
"""
    with open(BASE_DIR / "README_使用与提交清单.md", "w", encoding="utf-8") as f:
        f.write(content)


def main():
    build_notebooks()
    build_teacher_notes()
    build_student_worksheet()
    desc_wc = build_descriptive_paragraph()
    build_slides()
    video_wc = build_video_script()
    build_moodle_template(desc_wc)
    build_readme(desc_wc, video_wc)
    print(f"BUILD_COMPLETE | desc_wc={desc_wc} | video_wc={video_wc}")


if __name__ == "__main__":
    main()
