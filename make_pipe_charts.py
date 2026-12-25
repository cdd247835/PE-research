# -*- coding: utf-8 -*-
"""Charts for the plastic pipe testing industry review."""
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


def chart_output():
    W, H = 2000, 1000
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    years = ["2021", "2022", "2023", "2024", "2025"]
    out = [1660, 1645, 1619, 1530, 1495]
    growth = [-0.9, -1.58, -5.5, -2.3]

    left, right, top, bottom = 170, 1840, 120, 830
    plot_h = bottom - top
    centers = [360, 690, 1020, 1350, 1680]
    bar_w = 160

    for v in range(0, 1801, 300):
        y = bottom - (v / 1800) * plot_h
        d.line([(left, y), (right, y)], fill=LGREY, width=2)
        d.text((left - 20, y), str(v), font=font(23), fill=GREY, anchor="rm")

    for cx, v in zip(centers, out):
        y = bottom - (v / 1800) * plot_h
        d.rounded_rectangle([cx - bar_w / 2, y, cx + bar_w / 2, bottom], radius=8, fill=NAVY)
        d.text((cx, y - 20), f"{v:,}", font=font(27, True), fill=NAVY, anchor="mm")

    for v in range(-8, 3, 2):
        y = bottom - ((v + 8) / 10) * plot_h
        d.text((right + 20, y), f"{v}%", font=font(23), fill=GREY, anchor="lm")

    pts = []
    for cx, g in zip(centers[1:], growth):
        y = bottom - ((g + 8) / 10) * plot_h
        pts.append((cx, y))
    d.line(pts, fill=GOLD, width=9, joint="curve")
    for (cx, y), g in zip(pts, growth):
        d.ellipse([cx - 12, y - 12, cx + 12, y + 12], fill="white", outline=GOLD, width=8)
        label = f"{g:.1f}%"
        bbox = d.textbbox((cx, y - 40), label, font=font(24, True), anchor="mm")
        d.rounded_rectangle([bbox[0] - 8, bbox[1] - 5, bbox[2] + 8, bbox[3] + 5], radius=7, fill="white")
        d.text((cx, y - 40), label, font=font(24, True), fill=(140, 110, 20), anchor="mm")

    for cx, y in zip(centers, years):
        d.text((cx, 880), y, font=font(28, True), fill=(50, 50, 50), anchor="mm")

    lx, ly = 1120, 35
    d.rounded_rectangle([lx, ly, lx + 32, ly + 32], radius=4, fill=NAVY)
    d.text((lx + 48, ly + 16), "产量（万吨）", font=font(23), fill=(60, 60, 60), anchor="lm")
    d.line([(lx + 300, ly + 16), (lx + 360, ly + 16)], fill=GOLD, width=8)
    d.text((lx + 375, ly + 16), "同比增速", font=font(23), fill=(60, 60, 60), anchor="lm")

    img.save(os.path.join(OUT, "pipe_chart_output.png"), dpi=(220, 220))


def chart_global():
    W, H = 1800, 900
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    labels = ["2025", "2026", "2030"]
    values = [83.81, 89.13, 117.02]
    cols = [NAVY, BLUE, GOLD]

    left, right, top, bottom = 180, 1680, 100, 740
    plot_h = bottom - top
    maxv = 140
    centers = [420, 900, 1380]
    bar_w = 280

    for v in range(0, 141, 20):
        y = bottom - (v / maxv) * plot_h
        d.line([(left, y), (right, y)], fill=LGREY, width=2)
        d.text((left - 20, y), str(v), font=font(23), fill=GREY, anchor="rm")

    for cx, v, col in zip(centers, values, cols):
        y = bottom - (v / maxv) * plot_h
        d.rounded_rectangle([cx - bar_w / 2, y, cx + bar_w / 2, bottom], radius=10, fill=col)
        d.text((cx, y - 22), f"{v:.2f}", font=font(30, True), fill=col, anchor="mm")

    for cx, lab in zip(centers, labels):
        d.text((cx, 790), lab, font=font(30, True), fill=(50, 50, 50), anchor="mm")

    d.text((1180, 70), "CAGR 7.0%（2026—2030）", font=font(25, True), fill=GOLD, anchor="lm")
    d.text((180, 850), "单位：亿美元", font=font(22), fill=(140, 140, 140), anchor="lm")

    img.save(os.path.join(OUT, "pipe_chart_global.png"), dpi=(220, 220))


def chart_companies():
    W, H = 1800, 680
    img = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(img)

    data = [
        ("中国联塑", 243.15),
        ("公元股份", 61.76),
        ("伟星新材", 53.82),
        ("沧州明珠", 28.51),
    ]
    left_label = 90
    bar_x0 = 500
    bar_x1 = 1560
    top = 80
    row_h = 150
    bar_h = 70
    maxv = 260

    for i, (name, val) in enumerate(data):
        y = top + i * row_h
        d.text((left_label, y + bar_h / 2), name, font=font(30), fill=(45, 45, 45), anchor="lm")
        w = (val / maxv) * (bar_x1 - bar_x0)
        col = NAVY if i == 0 else (BLUE if i < 3 else LIGHT)
        d.rounded_rectangle([bar_x0, y, bar_x0 + w, y + bar_h], radius=8, fill=col)
        d.text((bar_x0 + w + 18, y + bar_h / 2), f"{val:.2f}", font=font(29, True), fill=col, anchor="lm")

    img.save(os.path.join(OUT, "pipe_chart_companies.png"), dpi=(220, 220))


if __name__ == "__main__":
    chart_output()
    chart_global()
    chart_companies()
    print("pipe charts done")
