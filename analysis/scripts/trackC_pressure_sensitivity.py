# -*- coding: utf-8 -*-
"""Quick internal analysis: dimensional variation versus hydrostatic pressure.

The calculation uses the eight-point OD/wall measurements and the nominal
ring stress of 12 MPa.  It is a sensitivity analysis, not a replacement for
the recorded hydrostatic test.
"""
from __future__ import annotations

from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(r"D:\质检院\research")
TIDY = ROOT / "analysis" / "data" / "tidy"
OUT = ROOT / "analysis" / "data"
AUDIT = OUT / "audit"

hyd = pd.read_csv(TIDY / "hydrostatic_measurements.csv")
dim = pd.read_csv(TIDY / "dimension_measurements.csv")
dim = dim[(dim["product_type"] == "pipe") & (dim["round_seq"] == 1)]
stats = (
    dim.pivot_table(
        index="sample_id",
        columns="feature",
        values="value_mm",
        aggfunc=["min", "mean", "max", "std", "size"],
    )
)
# Flatten MultiIndex columns into readable names.
stats.columns = [f"{feature}_{agg}" for agg, feature in stats.columns]
stats = stats.reset_index()

rows = []
for _, s in stats.iterrows():
    sid = s["sample_id"]
    h = hyd[hyd["sample_id"] == sid]
    e_min = float(s["壁厚_min"])
    e_mean = float(s["壁厚_mean"])
    e_max = float(s["壁厚_max"])
    od = float(s["外径_mean"])
    sigma_nom = 12.0
    p_min = 2 * sigma_nom * e_min / (od - e_min)
    p_mean = 2 * sigma_nom * e_mean / (od - e_mean)
    sigma_at_max = p_min * (od - e_max) / (2 * e_max)
    rows.append(
        {
            "sample_id": sid,
            "n_od": int(s["外径_size"]),
            "n_wall": int(s["壁厚_size"]),
            "od_mean_mm": od,
            "wall_min_mm": e_min,
            "wall_mean_mm": e_mean,
            "wall_max_mm": e_max,
            "wall_sd_mm": float(s["壁厚_std"]),
            "wall_cv_pct": float(s["壁厚_std"]) / e_mean * 100,
            "pressure_using_min_wall_mpa": p_min,
            "pressure_using_mean_wall_mpa": p_mean,
            "pressure_bias_mean_over_min_pct": (p_mean / p_min - 1) * 100,
            "stress_at_max_wall_mpa": sigma_at_max,
            "stress_nonuniformity_pct": (1 - sigma_at_max / sigma_nom) * 100,
            "n_hydro_specimens": int(len(h)),
            "recorded_pressure_mean_mpa": float(h["test_pressure_recorded_mpa"].mean()) if len(h) else np.nan,
            "recorded_pressure_vs_dim_min_pct": (
                (float(h["test_pressure_recorded_mpa"].mean()) / p_min - 1) * 100 if len(h) else np.nan
            ),
        }
    )
detail = pd.DataFrame(rows)
detail.to_csv(AUDIT / "trackC_pressure_sensitivity.csv", index=False, encoding="utf-8-sig")
summary = detail[
    [
        "sample_id", "n_od", "n_wall", "od_mean_mm", "wall_min_mm", "wall_mean_mm", "wall_max_mm",
        "wall_sd_mm", "wall_cv_pct", "pressure_using_min_wall_mpa", "pressure_using_mean_wall_mpa",
        "pressure_bias_mean_over_min_pct", "stress_at_max_wall_mpa", "stress_nonuniformity_pct",
        "n_hydro_specimens", "recorded_pressure_mean_mpa", "recorded_pressure_vs_dim_min_pct",
    ]
]
summary.to_csv(OUT / "trackC_summary.csv", index=False, encoding="utf-8-sig")
print(detail.to_string(index=False))
