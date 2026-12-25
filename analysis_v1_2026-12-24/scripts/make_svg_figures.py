# -*- coding: utf-8 -*-
"""Small dependency-free SVG figures for the audit report."""
from __future__ import annotations

import html
import math
from pathlib import Path

import pandas as pd

ROOT = Path(r"D:\质检院\research")
DATA = ROOT / "analysis" / "data"
FIG = ROOT / "analysis" / "figures"
FIG.mkdir(parents=True, exist_ok=True)

W, H = 920, 520
PL, PR, PT, PB = 90, 40, 80, 100
FONT = "Microsoft YaHei, SimHei, Noto Sans CJK SC, sans-serif"


def esc(s):
    return html.escape(str(s))


def svg_open(w=W, h=H):
    return [
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{w}" height="{h}" viewBox="0 0 {w} {h}">',
        f'<rect width="{w}" height="{h}" fill="#ffffff"/>',
        f'<style>text{{font-family:{FONT};fill:#1f2937}} .small{{font-size:12px;fill:#6b7280}} .axis{{stroke:#374151;stroke-width:1.2}} .grid{{stroke:#e5e7eb;stroke-width:1}} .title{{font-size:20px;font-weight:700}} .sub{{font-size:12px;fill:#6b7280}}</style>',
    ]


def svg_close():
    return ["</svg>"]


def y_scale(v, vmin, vmax, top=PT, bottom=H - PB):
    if vmax == vmin:
        vmax = vmin + 1
    return bottom - (v - vmin) / (vmax - vmin) * (bottom - top)


def axes(vmin, vmax, ylab, yticks, x0=PL, x1=W - PR, top=PT, bottom=H - PB):
    out = []
    # horizontal grid + y ticks
    for t in yticks:
        y = y_scale(t, vmin, vmax, top, bottom)
        out.append(f'<line class="grid" x1="{x0}" y1="{y:.1f}" x2="{x1}" y2="{y:.1f}"/>')
        out.append(f'<text x="{x0-10}" y="{y+4:.1f}" text-anchor="end" class="small">{t:g}</text>')
    out.append(f'<line class="axis" x1="{x0}" y1="{top}" x2="{x0}" y2="{bottom}"/>')
    out.append(f'<line class="axis" x1="{x0}" y1="{bottom}" x2="{x1}" y2="{bottom}"/>')
    out.append(f'<text x="18" y="{(top+bottom)/2:.1f}" transform="rotate(-90 18 {(top+bottom)/2:.1f})" text-anchor="middle" class="sub">{esc(ylab)}</text>')
    return out


def title_block(title, subtitle):
    return [
        f'<text x="{PL}" y="38" class="title">{esc(title)}</text>',
        f'<text x="{PL}" y="58" class="sub">{esc(subtitle)}</text>',
    ]


# ---------------------------------------------------------------------------
# 1. ash rounds
# ---------------------------------------------------------------------------
ash = pd.read_csv(DATA / "ash_summary.csv")
ash = ash[(ash["analysis_set"] == "pipe_primary") & (~ash["variant"].fillna("").isin(["石英"]))]
rounds = [1, 2, 3]
samples = ["7551-160", "7552-25", "7552-50", "7553-75", "7554-110", "7555-225"]
colors = {1: "#1f77b4", 2: "#d62728", 3: "#2ca02c"}
out = svg_open()
out += title_block("灰分：同一编号不同轮次的结果", "点=该轮全部重复的均值；连线仅用于显示同一编号内的变化")
vmin, vmax = 0, 0.5
out += axes(vmin, vmax, "灰分 (%)", [0, 0.1, 0.2, 0.3, 0.4, 0.5])
x0, x1 = PL, W - PR
step = (x1 - x0) / len(samples)
for i, sid in enumerate(samples):
    x = x0 + step * (i + 0.5)
    vals = []
    for rnd in rounds:
        d = ash[(ash["sample_id"] == sid) & (ash["round_seq"] == rnd)]
        if len(d):
            v = float(d.iloc[0]["mean_all"])
            vals.append((rnd, v))
    for a, b in zip(vals, vals[1:]):
        out.append(f'<line x1="{x:.1f}" y1="{y_scale(a[1], vmin, vmax):.1f}" x2="{x:.1f}" y2="{y_scale(b[1], vmin, vmax):.1f}" stroke="#9ca3af" stroke-width="1.5"/>')
    for rnd, v in vals:
        out.append(f'<circle cx="{x:.1f}" cy="{y_scale(v, vmin, vmax):.1f}" r="6" fill="{colors[rnd]}" stroke="#ffffff" stroke-width="1.5"/>')
        out.append(f'<text x="{x:.1f}" y="{y_scale(v, vmin, vmax)-11:.1f}" text-anchor="middle" class="small">{v:.3f}</text>')
    out.append(f'<text x="{x:.1f}" y="{H-PB+24}" text-anchor="middle" class="small">{esc(sid)}</text>')
# legend
lx = W - PR - 150
for j, rnd in enumerate(rounds):
    out.append(f'<circle cx="{lx}" cy="{PT+20+j*22}" r="5" fill="{colors[rnd]}"/>')
    out.append(f'<text x="{lx+12}" y="{PT+24+j*22}" class="small">第{rnd}轮</text>')
out += svg_close()
(FIG / "ash_rounds.svg").write_text("\n".join(out), encoding="utf-8")

# ---------------------------------------------------------------------------
# 2. ash location variants 8379-110
# ---------------------------------------------------------------------------
rows = [
    ("全部5个重复", 0.137885),
    ("“浅”3个重复", 0.066070),
    ("“深”3个重复", 0.208945),
]
out = svg_open()
out += title_block("8379-110 灰分的分区差异", "浅/深的具体含义待确认；这里只展示记录分区")
vmin, vmax = 0, 0.25
out += axes(vmin, vmax, "灰分 (%)", [0, 0.05, 0.1, 0.15, 0.2, 0.25])
x0, x1 = PL, W - PR
step = (x1 - x0) / len(rows)
for i, (lab, v) in enumerate(rows):
    x = x0 + step * (i + 0.5)
    y = y_scale(v, vmin, vmax)
    out.append(f'<rect x="{x-60:.1f}" y="{y:.1f}" width="120" height="{H-PB-y:.1f}" fill="#60a5fa"/>')
    out.append(f'<text x="{x:.1f}" y="{y-10:.1f}" text-anchor="middle" class="small">{v:.4f}%</text>')
    out.append(f'<text x="{x:.1f}" y="{H-PB+24}" text-anchor="middle" class="small">{esc(lab)}</text>')
out += svg_close()
(FIG / "ash_location_8379.svg").write_text("\n".join(out), encoding="utf-8")

# ---------------------------------------------------------------------------
# 3. reversion vs SDR
# ---------------------------------------------------------------------------
rev = pd.read_csv(DATA / "reversion_summary.csv")
out = svg_open()
out += title_block("纵向回缩率与SDR的关系", "探索性：口径、壁厚、批次/厂家未受控，不能据此作因果结论")
vmin, vmax = 1.0, 2.7
out += axes(vmin, vmax, "纵向回缩率 (%)", [1.0, 1.4, 1.8, 2.2, 2.6])
xmin, xmax = 10.0, 21.5
x0, x1 = PL, W - PR
def x_scale(v):
    return x0 + (v - xmin) / (xmax - xmin) * (x1 - x0)
# vertical grid for SDR
for t in [10, 12, 14, 16, 18, 20]:
    xx = x_scale(t)
    out.append(f'<line class="grid" x1="{xx:.1f}" y1="{PT}" x2="{xx:.1f}" y2="{H-PB}"/>')
    out.append(f'<text x="{xx:.1f}" y="{H-PB+22}" text-anchor="middle" class="small">{t}</text>')
out.append(f'<text x="{(x0+x1)/2:.1f}" y="{H-28}" text-anchor="middle" class="sub">SDR = 外径 / 壁厚</text>')
for _, row in rev.iterrows():
    x = x_scale(float(row["SDR"]))
    y = y_scale(float(row["mean_all"]), vmin, vmax)
    color = "#2563eb" if str(row["file_key"]) == "pipe_7551_7556" else "#dc2626"
    out.append(f'<circle cx="{x:.1f}" cy="{y:.1f}" r="6" fill="{color}" stroke="#ffffff" stroke-width="1.5"/>')
    label = str(row["sample_id"]).replace("*", "\n")
    out.append(f'<text x="{x+8:.1f}" y="{y-8:.1f}" class="small">{esc(row["sample_id"])}</text>')
# legend
out.append(f'<circle cx="{W-PR-150}" cy="{PT+20}" r="5" fill="#2563eb"/><text x="{W-PR-138}" y="{PT+24}" class="small">7551-7556</text>')
out.append(f'<circle cx="{W-PR-150}" cy="{PT+42}" r="5" fill="#dc2626"/><text x="{W-PR-138}" y="{PT+46}" class="small">8379-8383</text>')
out += svg_close()
(FIG / "reversion_vs_sdr.svg").write_text("\n".join(out), encoding="utf-8")

print("wrote", [p.name for p in sorted(FIG.glob("*.svg"))])
