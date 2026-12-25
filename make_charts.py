# -*- coding: utf-8 -*-
"""Generate report charts with PIL (no matplotlib needed)."""
import os
from PIL import Image, ImageDraw, ImageFont

OUT = os.path.dirname(os.path.abspath(__file__))
FONT_R = "C:/Windows/Fonts/msyh.ttc"
FONT_B = "C:/Windows/Fonts/msyhbd.ttc"

NAVY = (31, 56, 100)
BLUE = (46, 117, 182)
LIGHT = (143, 170, 220)
GOLD = (201, 162, 39)
GREY = (89, 89, 89)
LGREY = (230, 230, 230)
TEAL = (47, 158, 143)


def font(size, bold=False):
    return ImageFont.truetype(FONT_B if bold else FONT_R, size)


def center_text(draw, xy, text, f, fill):
    draw.text(xy, text, font=f, fill=fill, anchor="mm")


def chart_revenue():
    W, H = 2000, 1020
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    years = ["2022", "2023", "2024", "2025"]
    rev = [4275.84, 4670.09, 4875.97, 5303.08]
    inst = [52769, 53834, 53057, 54340]

    left, right, top, bottom = 170, 1840, 120, 850
    plot_h = bottom - top
    centers = [400, 800, 1200, 1600]
    bar_w = 190

    # grid + left axis
    for v in range(0, 7000, 1000):
        y = bottom - (v / 6000) * plot_h
        d.line([(left, y), (right, y)], fill=LGREY, width=2)
        d.text((left - 20, y), str(v), font=font(24), fill=GREY, anchor="rm")

    # bars
    for cx, v in zip(centers, rev):
        y = bottom - (v / 6000) * plot_h
        d.rounded_rectangle([cx - bar_w / 2, y, cx + bar_w / 2, bottom], radius=8, fill=NAVY)
        d.text((cx, y - 22), f"{v:,.2f}", font=font(28, True), fill=NAVY, anchor="mm")

    # right axis
    for v in range(48000, 58000, 2000):
        y = bottom - ((v - 48000) / (58000 - 48000)) * plot_h
        d.text((right + 20, y), f"{v:,}", font=font(24), fill=GREY, anchor="lm")

    # line for institution count
    pts = []
    for cx, v in zip(centers, inst):
        y = bottom - ((v - 48000) / (58000 - 48000)) * plot_h
        pts.append((cx, y))
    d.line(pts, fill=GOLD, width=9, joint="curve")
    for (cx, y), v in zip(pts, inst):
        d.ellipse([cx - 12, y - 12, cx + 12, y + 12], fill="white", outline=GOLD, width=8)
        label = f"{v:,}"
        bbox = d.textbbox((cx, y - 38), label, font=font(26, True), anchor="mm")
        d.rounded_rectangle([bbox[0] - 10, bbox[1] - 6, bbox[2] + 10, bbox[3] + 6], radius=8, fill="white")
        d.text((cx, y - 38), label, font=font(26, True), fill=(140, 110, 20), anchor="mm")

    # x labels
    for cx, y in zip(centers, years):
        d.text((cx, 900), y, font=font(30, True), fill=(50, 50, 50), anchor="mm")

    # legend
    lx, ly = 1120, 35
    d.rounded_rectangle([lx, ly, lx + 34, ly + 34], radius=4, fill=NAVY)
    d.text((lx + 50, ly + 17), "营业收入（亿元）", font=font(24), fill=(60, 60, 60), anchor="lm")
    d.line([(lx + 330, ly + 17), (lx + 390, ly + 17)], fill=GOLD, width=8)
    d.text((lx + 405, ly + 17), "机构数量（家）", font=font(24), fill=(60, 60, 60), anchor="lm")

    img.save(os.path.join(OUT, "chart_revenue.png"), dpi=(220, 220))


def chart_regions():
    W, H = 1800, 820
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    data = [("亚太", 32, NAVY), ("欧洲", 32, BLUE), ("北美", 24, TEAL), ("其他", 12, (176, 176, 176))]
    cx, cy, r, inner = 520, 410, 310, 155
    bbox = [cx - r, cy - r, cx + r, cy + r]
    start = 90.0
    total = sum(x[1] for x in data)
    for name, val, col in data:
        extent = 360.0 * val / total
        d.pieslice(bbox, start, start + extent, fill=col)
        start += extent
    # inner hole
    d.ellipse([cx - inner, cy - inner, cx + inner, cy + inner], fill="white")
    d.text((cx, cy - 18), "全球TIC", font=font(40, True), fill=NAVY, anchor="mm")
    d.text((cx, cy + 32), "区域结构", font=font(32), fill=GREY, anchor="mm")

    lx, ly = 940, 220
    for i, (name, val, col) in enumerate(data):
        y = ly + i * 100
        d.rounded_rectangle([lx, y, lx + 44, y + 44], radius=5, fill=col)
        d.text((lx + 70, y + 22), f"{name}", font=font(32), fill=(50, 50, 50), anchor="lm")
        d.text((lx + 300, y + 22), f"{val}%", font=font(34, True), fill=col, anchor="lm")

    img.save(os.path.join(OUT, "chart_regions.png"), dpi=(220, 220))


def chart_companies():
    W, H = 1900, 1240
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    data = [
        ("Eurofins（卢森堡）", 7.95),
        ("SGS（瑞士）", 7.85),
        ("Bureau Veritas（法国）", 7.05),
        ("DEKRA（德国）", 4.80),
        ("Intertek（英国）", 4.39),
        ("TÜV SÜD（德国）", 3.92),
        ("TÜV Rheinland（德国）", 3.25),
        ("UL Solutions（美国）", 3.05),
        ("Applus+（西班牙）", 2.55),
        ("DNV（挪威）", 2.23),
        ("Kiwa（荷兰）", 1.85),
        ("TÜV NORD（德国）", 1.85),
    ]
    left_label = 90
    bar_x0 = 560
    bar_x1 = 1660
    top = 40
    row_h = 92
    bar_h = 46
    maxv = 8.2

    for i, (name, val) in enumerate(data):
        y = top + i * row_h
        d.text((left_label, y + bar_h / 2), name, font=font(28), fill=(45, 45, 45), anchor="lm")
        w = (val / maxv) * (bar_x1 - bar_x0)
        col = NAVY if i < 4 else (BLUE if i < 8 else LIGHT)
        d.rounded_rectangle([bar_x0, y, bar_x0 + w, y + bar_h], radius=6, fill=col)
        d.text((bar_x0 + w + 16, y + bar_h / 2), f"{val:.2f}", font=font(27, True), fill=col, anchor="lm")

    img.save(os.path.join(OUT, "chart_companies.png"), dpi=(220, 220))


if __name__ == "__main__":
    chart_revenue()
    chart_regions()
    chart_companies()
    print("charts done")
