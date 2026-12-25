# -*- coding: utf-8 -*-
"""
Turn the tidy tables into analysis-ready summaries, audit flags and a single
long table.  This script never writes to the source .xlsx files.
"""
from __future__ import annotations

import json
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(r"D:\质检院\research")
TIDY = ROOT / "analysis" / "data" / "tidy"
AUDIT = ROOT / "analysis" / "data" / "audit"
OUT = ROOT / "analysis" / "data"
for _p in (AUDIT, OUT):
    _p.mkdir(parents=True, exist_ok=True)


def read(name):
    return pd.read_csv(TIDY / name)


def write(df, name):
    df.to_csv(OUT / name, index=False, encoding="utf-8-sig")


def safe_nan(x):
    return None if pd.isna(x) else x


# ---------------------------------------------------------------------------
# ash
# ---------------------------------------------------------------------------
ash = read("ash_replicates.csv")
ash_blocks = pd.read_csv(AUDIT / "ash_blocks.csv")

for c in ("variant", "round_label"):
    ash[c] = ash[c].fillna("")
    ash_blocks[c] = ash_blocks[c].fillna("")


def ash_analysis_set(row, has_block_flag=True):
    if row["file_key"] in {"pipe_7551_7556", "pipe_8379_8383"}:
        return "pipe_primary"
    if row["file_key"] == "record_7449_7453":
        if has_block_flag:
            return (
                "duplicate_formula_error"
                if row.get("flag_recorded_uses_empty_mass_denominator", False)
                else "conflicting_legacy"
            )
        # Replicate-level check against the wrong-denominator calculation.
        a, b = row.get("ash_pct_recorded"), row.get("ash_pct_calc_using_empty")
        if a is not None and b is not None and abs(a - b) < 1e-4:
            return "duplicate_formula_error"
        return "conflicting_legacy"
    if row["file_key"] == "fittings_8610_8615":
        return "mislabeled_retest"
    return "other"


ash["analysis_set"] = ash.apply(lambda r: ash_analysis_set(r, has_block_flag=False), axis=1)
ash_blocks["analysis_set"] = ash_blocks.apply(lambda r: ash_analysis_set(r, has_block_flag=True), axis=1)

ash["flag_un_numbered_header"] = ~ash["replicate_header"].astype(str).str.fullmatch(r"\d+(\.\d+)?")
ash["notes"] = ""
ash.loc[ash["analysis_set"] == "duplicate_formula_error", "notes"] += (
    "recorded ash% uses the empty-crucible mass as denominator; do not pool. "
)
ash.loc[ash["analysis_set"] == "mislabeled_retest", "notes"] += (
    "ash sheet inside the fittings workbook is labelled 7551-160; confirm provenance. "
)
ash.loc[ash["analysis_set"] == "conflicting_legacy", "notes"] += (
    "formula is correct, but the result conflicts with the current 7551-7556 result; "
    "treat as legacy/alternate method until provenance is confirmed. "
)
ash.loc[ash["variant"] == "石英", "notes"] += (
    "quartz crucible; sample mass about 2.3 g versus about 10 g for porcelain. "
)
ash.loc[ash["round_label"] == "new", "notes"] += "marked new. "
ash.loc[ash["flag_un_numbered_header"], "notes"] += (
    "extra column not numbered in the header. "
)

ash_agg = (
    ash.groupby(
        ["file_key", "sheet", "sample_id", "sample_label", "variant", "round_seq", "round_label", "analysis_set"],
        dropna=False,
    )
    .agg(
        n=("ash_pct_calc", "size"),
        mean_all=("ash_pct_calc", "mean"),
        sd_all=("ash_pct_calc", "std"),
        min_all=("ash_pct_calc", "min"),
        max_all=("ash_pct_calc", "max"),
    )
    .reset_index()
)
ash_agg["cv_all_pct"] = ash_agg["sd_all"] / ash_agg["mean_all"] * 100
ash_summary = ash_blocks.merge(
    ash_agg[
        [
            "file_key", "sheet", "sample_id", "sample_label", "variant", "round_seq", "round_label",
            "analysis_set", "n", "mean_all", "sd_all", "cv_all_pct", "min_all", "max_all",
        ]
    ],
    on=["file_key", "sheet", "sample_id", "sample_label", "variant", "round_seq", "round_label", "analysis_set"],
    how="left",
)
notes_agg = (
    ash.groupby(
        ["file_key", "sheet", "sample_id", "sample_label", "variant", "round_seq", "round_label", "analysis_set"],
        dropna=False,
    )["notes"]
    .agg(lambda x: " ".join(sorted({str(v).strip() for v in x if str(v).strip()})))
    .reset_index()
    .rename(columns={"notes": "block_notes"})
)
ash_summary = ash_summary.merge(
    notes_agg,
    on=["file_key", "sheet", "sample_id", "sample_label", "variant", "round_seq", "round_label", "analysis_set"],
    how="left",
)
ash_summary["notes"] = ash_summary["block_notes"].fillna("")
ash_summary = ash_summary.drop(columns=["block_notes"])
# The 7449 sheet's mismatch is a denominator/formula error, not a choice of
# replicate subset; keep the two audit flags separate.
ash_summary["flag_mean_uses_subset"] = (
    ash_summary["flag_mean_uses_subset"] & ~ash_summary["flag_recorded_uses_empty_mass_denominator"]
)
write(ash_summary, "ash_summary.csv")

# paired rounds / variants for the same base sample
pairs = []
primary_blocks = ash_summary[ash_summary["analysis_set"] == "pipe_primary"].copy()
for (file_key, sample_id), d in primary_blocks.groupby(["file_key", "sample_id"]):
    d = d.sort_values("round_seq")
    for i in range(len(d)):
        for j in range(i + 1, len(d)):
            a = d.iloc[i]
            b = d.iloc[j]
            pairs.append(
                {
                    "file_key": file_key,
                    "sample_id": sample_id,
                    "a_round_seq": a["round_seq"],
                    "a_variant": a["variant"],
                    "a_label": a["sample_label"],
                    "a_n": a["n"],
                    "a_mean": a["mean_all"],
                    "b_round_seq": b["round_seq"],
                    "b_variant": b["variant"],
                    "b_label": b["sample_label"],
                    "b_n": b["n"],
                    "b_mean": b["mean_all"],
                    "ratio_b_over_a": b["mean_all"] / a["mean_all"] if a["mean_all"] else np.nan,
                    "diff_b_minus_a_pct": b["mean_all"] - a["mean_all"],
                    "comparison_type": (
                        "crucible"
                        if "石英" in {str(a["variant"]), str(b["variant"])}
                        else ("location" if a["variant"] != b["variant"] else "round")
                    ),
                }
            )
ash_round_pairs = pd.DataFrame(pairs)
write(ash_round_pairs, "ash_round_pairs.csv")

# Compare the current 7551-7556 final ash results with the 7449 legacy sheet
# for the same nominal sample.  This is a provenance check, not a replicate.
cur = ash_summary[
    (ash_summary["file_key"] == "pipe_7551_7556")
    & (ash_summary["analysis_set"] == "pipe_primary")
].copy()
leg = ash_summary[
    (ash_summary["file_key"] == "record_7449_7453")
    & (ash_summary["analysis_set"].isin(["duplicate_formula_error", "conflicting_legacy"]))
].copy()
for d in (cur, leg):
    d["_variant"] = d["variant"].fillna("")
leg = leg.rename(
    columns={
        "mean_all": "legacy_mean_calc",
        "mean_recorded": "legacy_mean_recorded",
        "n": "legacy_n",
        "analysis_set": "legacy_status",
        "sample_label": "legacy_label",
    }
)
version_pairs = cur.merge(
    leg[
        [
            "sample_id", "_variant", "legacy_mean_calc", "legacy_mean_recorded",
            "legacy_n", "legacy_status", "legacy_label",
        ]
    ],
    on=["sample_id", "_variant"],
    how="left",
)
version_pairs["legacy_over_current_recorded"] = (
    version_pairs["legacy_mean_recorded"] / version_pairs["mean_all"]
)
version_pairs["legacy_over_current_calc"] = (
    version_pairs["legacy_mean_calc"] / version_pairs["mean_all"]
)
version_pairs = version_pairs[
    [
        "file_key", "sample_id", "variant", "sample_label", "n", "mean_all",
        "legacy_label", "legacy_mean_recorded", "legacy_mean_calc",
        "legacy_n", "legacy_status", "legacy_over_current_recorded",
        "legacy_over_current_calc",
    ]
]
write(version_pairs, "ash_version_pairs.csv")

# ---------------------------------------------------------------------------
# reversion
# ---------------------------------------------------------------------------
rev = read("reversion_measurements.csv")
rev_blocks = pd.read_csv(AUDIT / "reversion_blocks.csv")
rev_agg = (
    rev.groupby(["file_key", "sample_label", "sample_id"], dropna=False)
    .agg(
        n_rows=("reversion_calc_pct", "size"),
        mean_all=("reversion_calc_pct", "mean"),
        sd_all=("reversion_calc_pct", "std"),
        min_all=("reversion_calc_pct", "min"),
        max_all=("reversion_calc_pct", "max"),
    )
    .reset_index()
)
rev_summary = rev_blocks.merge(rev_agg, on=["file_key", "sample_label", "sample_id"], how="left")
rev_summary["cv_all_pct"] = rev_summary["sd_all"] / rev_summary["mean_all"] * 100
rev_summary["SDR"] = rev_summary["nominal_od_mm"] / rev_summary["nominal_wall_mm"]
rev_summary["column_order"] = np.where(
    rev_summary["flag_mixed_column_order"],
    "mixed",
    np.where(rev_summary["n_L0_original"] > 0, "L0>=L1", "L0<L1"),
)
rev_summary["analysis_set"] = np.where(
    rev_summary["sample_id"] == "7553-110*6.6", "pipe_primary_label_check", "pipe_primary"
)
rev_summary["notes"] = ""
rev_summary.loc[rev_summary["flag_mean_excludes_first_group"], "notes"] += (
    "recorded mean uses only rows 32-43 (12 of 24 values); recomputed all-24 mean is in mean_all. "
)
rev_summary.loc[rev_summary["flag_max_diff"], "notes"] += "recorded max differs from all-24 max. "
rev_summary.loc[rev_summary["sample_id"] == "7553-110*6.6", "notes"] += (
    "reversion sheet labels this 7553-110; dimension/hydrostatic sheets use 7554-110. "
)
write(rev_summary, "reversion_summary.csv")

# ---------------------------------------------------------------------------
# dimensions
# ---------------------------------------------------------------------------
dim = read("dimension_measurements.csv")
dim["spec_text"] = dim["spec_text"].fillna("")
dim_agg = (
    dim.groupby(
        [
            "file_key", "product_type", "sample_id", "sample_label", "round_seq", "round_label",
            "feature", "feature_kind", "spec_text", "spec_low", "spec_high", "spec_relation",
        ],
        dropna=False,
    )
    .agg(
        n=("value_mm", "size"),
        mean_mm=("value_mm", "mean"),
        sd_mm=("value_mm", "std"),
        min_mm=("value_mm", "min"),
        max_mm=("value_mm", "max"),
    )
    .reset_index()
)
dim_agg["cv_pct"] = dim_agg["sd_mm"] / dim_agg["mean_mm"] * 100
dim_agg["n_below_spec"] = np.nan
dim_agg["n_above_spec"] = np.nan
dim_agg["n_out_of_spec"] = np.nan
for i, row in dim_agg.iterrows():
    low, high = row["spec_low"], row["spec_high"]
    if pd.notna(low) and pd.notna(high) and low != high:
        vals = dim[(dim["sample_id"] == row["sample_id"]) & (dim["feature"] == row["feature"]) & (dim["round_seq"] == row["round_seq"])]["value_mm"]
        dim_agg.at[i, "n_below_spec"] = int((vals < low).sum())
        dim_agg.at[i, "n_above_spec"] = int((vals > high).sum())
        dim_agg.at[i, "n_out_of_spec"] = int(((vals < low) | (vals > high)).sum())
dim_agg["flag_wall_gt_50mm"] = (dim_agg["feature_kind"] == "壁厚") & (dim_agg["max_mm"] > 50)
dim_agg["flag_all_od_above_spec"] = (
    (dim_agg["feature_kind"] == "外径") & (dim_agg["n_above_spec"].fillna(0) == dim_agg["n"])
)
write(dim_agg, "dimension_summary.csv")

# ---------------------------------------------------------------------------
# elongation
# ---------------------------------------------------------------------------
elong = read("elongation_measurements.csv")
elong["status"] = elong["status"].fillna("")
elong_agg = (
    elong.groupby(["file_key", "sample_id", "sample_label", "speed", "limit", "gauge_length_mm"], dropna=False)
    .agg(
        n=("elongation_calc_pct", "size"),
        mean_pct=("elongation_calc_pct", "mean"),
        sd_pct=("elongation_calc_pct", "std"),
        min_pct=("elongation_calc_pct", "min"),
        max_pct=("elongation_calc_pct", "max"),
        n_censored=("censored_not_broken", "sum"),
        n_blank_status=("status", lambda x: int((x == "").sum())),
    )
    .reset_index()
)
elong_agg["cv_pct"] = elong_agg["sd_pct"] / elong_agg["mean_pct"] * 100
elong_agg["flag_missing_speed"] = elong_agg["speed"].fillna("") == ""
elong_agg["flag_mixed_speed"] = elong_agg["speed"].fillna("").str.contains(r"\|")
elong_agg["flag_censored"] = elong_agg["n_censored"] > 0
write(elong_agg, "elongation_summary.csv")

dup = elong.copy()
dup["key"] = dup["gauge_length_mm"].astype(str) + "|" + dup["B_value_mm"].astype(str) + "|" + dup["elongation_recorded_pct"].astype(str)
dup_groups = (
    dup.groupby("key")
    .agg(n_rows=("sample_id", "size"), n_samples=("sample_id", "nunique"), sample_ids=("sample_id", lambda x: " | ".join(sorted(set(x)))))
    .reset_index()
)
dup_groups = dup_groups[(dup_groups["n_rows"] > 1) & (dup_groups["n_samples"] > 1)].copy()
dup_groups["gauge_length_mm"] = dup_groups["key"].str.split("|").str[0].astype(float)
dup_groups["B_value_mm"] = dup_groups["key"].str.split("|").str[1].astype(float)
dup_groups["elongation_recorded_pct"] = dup_groups["key"].str.split("|").str[2].astype(float)
write(dup_groups, "elongation_duplicate_values.csv")

# ---------------------------------------------------------------------------
# hydrostatic
# ---------------------------------------------------------------------------
hyd = read("hydrostatic_measurements.csv")
hyd_summary = (
    hyd.groupby(["file_key", "sample_id", "sample_label", "nominal_od_mm", "nominal_wall_mm"], dropna=False)
    .agg(
        n=("test_pressure_recorded_mpa", "size"),
        all_survived_100h=("result", lambda x: bool((x == "survived_100h").all())),
        mean_pressure_mpa=("test_pressure_recorded_mpa", "mean"),
        min_pressure_mpa=("test_pressure_recorded_mpa", "min"),
        max_pressure_mpa=("test_pressure_recorded_mpa", "max"),
        max_abs_pressure_diff_mpa=("pressure_diff_mpa", lambda x: float(np.nanmax(np.abs(x)))),
    )
    .reset_index()
)
write(hyd_summary, "hydrostatic_summary.csv")

# ---------------------------------------------------------------------------
# carbon black + density
# ---------------------------------------------------------------------------
cb = read("carbon_black_measurements.csv")
dens = read("density_measurements.csv")
cb["sample_id"] = cb["sample_id"].astype(str)
dens["sample_id"] = dens["sample_id"].astype(str)
cb_mean = (
    cb.groupby(["sample_id", "surface_type", "thickness_mm"], dropna=False)
    .agg(carbon_black_mean_pct=("carbon_black_pct_calc", "mean"), carbon_black_sd_pct=("carbon_black_pct_calc", "std"), n_cb=("carbon_black_pct_calc", "size"))
    .reset_index()
)
dens_pe = dens[dens["material_group"] == "PE"]
dens_mean = (
    dens_pe.groupby("sample_id", dropna=False)
    .agg(density_mean_g_cm3=("density_recorded_g_cm3", "mean"), density_sd_g_cm3=("density_recorded_g_cm3", "std"), n_density=("density_recorded_g_cm3", "size"))
    .reset_index()
)
cb_density = cb_mean.merge(dens_mean, on="sample_id", how="inner")
cb_density = cb_density.sort_values("sample_id")
if len(cb_density) >= 2:
    x = cb_density["carbon_black_mean_pct"].to_numpy(float)
    y = cb_density["density_mean_g_cm3"].to_numpy(float)
    slope, intercept = np.polyfit(x, y, 1)
    pred = slope * x + intercept
    r = float(np.corrcoef(x, y)[0, 1])
    r2 = float(1 - np.sum((y - pred) ** 2) / np.sum((y - y.mean()) ** 2))
else:
    slope = intercept = r = r2 = np.nan
cb_density["linear_fit_pred_density"] = slope * cb_density["carbon_black_mean_pct"] + intercept
write(cb_density, "carbon_black_density_summary.csv")

# ---------------------------------------------------------------------------
# crucible tare
# ---------------------------------------------------------------------------
tare = read("crucible_tare.csv")
tare_summary = (
    tare.groupby("volume_ml", dropna=False)
    .agg(n=("mass_g", "size"), mean_g=("mass_g", "mean"), sd_g=("mass_g", "std"), min_g=("mass_g", "min"), max_g=("mass_g", "max"))
    .reset_index()
)
tare_summary["cv_pct"] = tare_summary["sd_g"] / tare_summary["mean_g"] * 100
write(tare_summary, "crucible_tare_summary.csv")

# ---------------------------------------------------------------------------
# long table
# ---------------------------------------------------------------------------
long_rows = []


def add_long(df, test, feature, value_col, recorded_col, unit, status_col=None, condition_cols=None, notes_col="notes", analysis_set_col="analysis_set"):
    for _, row in df.iterrows():
        cond = ""
        if condition_cols:
            cond = "; ".join(f"{c}={row[c]}" for c in condition_cols if pd.notna(row[c]) and str(row[c]) != "")
        long_rows.append(
            {
                "file_key": row.get("file_key", ""),
                "source_file": row.get("file_name", ""),
                "source_sheet": row.get("sheet", ""),
                "product_type": row.get("product_type", ""),
                "sample_id": row.get("sample_id", ""),
                "sample_label": row.get("sample_label", ""),
                "variant": row.get("variant", ""),
                "test": test,
                "feature": feature(row) if callable(feature) else feature,
                "replicate": row.get("replicate", row.get("measurement_index", "")),
                "group": row.get("group", ""),
                "condition": cond,
                "value": row.get(value_col, np.nan),
                "unit": unit,
                "recorded_value": row.get(recorded_col, np.nan),
                "recomputed_value": row.get(value_col, np.nan),
                "status": row.get(status_col, "") if status_col else "",
                "analysis_set": row.get(analysis_set_col, ""),
                "source_row": row.get("source_row", ""),
                "source_col": row.get("source_col", ""),
                "notes": row.get(notes_col, ""),
            }
        )


add_long(
    ash,
    "ash_content",
    "ash_content",
    "ash_pct_calc",
    "ash_pct_recorded",
    "%",
    condition_cols=["round_seq", "round_label", "variant"],
)
add_long(
    dim,
    "dimension",
    lambda r: r["feature"],
    "value_mm",
    "value_mm",
    "mm",
    condition_cols=["round_seq", "round_label"],
)
add_long(
    rev,
    "longitudinal_reversion",
    "longitudinal_reversion",
    "reversion_calc_pct",
    "reversion_recorded_pct",
    "%",
    condition_cols=["group", "column_order"],
)
add_long(
    hyd,
    "hydrostatic",
    "test_pressure",
    "test_pressure_recorded_mpa",
    "test_pressure_recorded_mpa",
    "MPa",
    status_col="result",
    condition_cols=["equipment", "ring_stress_mpa", "test_duration_h"],
)
add_long(
    elong,
    "elongation_at_break",
    "elongation_at_break",
    "elongation_calc_pct",
    "elongation_recorded_pct",
    "%",
    status_col="status",
    condition_cols=["speed", "limit", "gauge_length_mm"],
)
add_long(
    cb,
    "carbon_black_content",
    "carbon_black_content",
    "carbon_black_pct_calc",
    "carbon_black_pct_recorded",
    "%",
    condition_cols=["surface_type", "thickness_mm"],
)
add_long(
    dens,
    "density",
    "density",
    "density_recorded_g_cm3",
    "density_recorded_g_cm3",
    "g/cm3",
    condition_cols=["medium"],
)
add_long(
    read("mfr_summary.csv"),
    "melt_mass_flow_rate",
    "MFR",
    "mfr_recorded_g_10min",
    "mfr_recorded_g_10min",
    "g/10 min",
    condition_cols=["interval_s"],
)
add_long(
    tare,
    "crucible_tare",
    "crucible_mass",
    "mass_g",
    "mass_g",
    "g",
    condition_cols=["volume_ml"],
)

long = pd.DataFrame(long_rows)
long.insert(0, "record_id", [f"R{i+1:05d}" for i in range(len(long))])
long = long[
    [
        "record_id", "file_key", "source_file", "source_sheet", "product_type", "sample_id", "sample_label",
        "variant", "test", "feature", "replicate", "group", "condition", "value", "unit", "recorded_value",
        "recomputed_value", "status", "analysis_set", "source_row", "source_col", "notes",
    ]
]
write(long, "measurements_long.csv")

# ---------------------------------------------------------------------------
# data audit findings (human-readable, also saved as CSV)
# ---------------------------------------------------------------------------
findings = [
    {
        "category": "灰分-公式",
        "file": "数据记录7449~F7453.xlsx",
        "sheet": "灰分",
        "finding": "7449 灰分表前3个样品仍把空坩埚质量当分母：((B7-B4)/B4)*100，而不是除以试样质量B6；7553-7555已改为正确分母。",
        "evidence": "7551-160记录0.0651%，按正确公式应为0.3522%；7551-160-石英0.0591%应为0.4268%；7552-25 0.0505%应为0.3340%。",
        "action": "该表只作审计留档，不进入统计；以7551-7556管.xlsx原始称量数据重算。",
    },
    {
        "category": "灰分-版本冲突",
        "file": "数据记录7449~F7453.xlsx; 7551-7556管.xlsx",
        "sheet": "灰分",
        "finding": "7449 中7553-75/7554-110/7555-225的公式已正确，但结果为0.3156%/0.3428%/0.2490%，与7551当前最终值0.0358%/0.0848%/0.0906%相差约2.7—8.8倍；按GB/T 13663.2-2018的≤0.1%限值，两者判定相反。",
        "evidence": "同一编号、不同工作簿；7449值全部>0.1%，7551值全部<0.1%（石英组除外）。",
        "action": "确认7449是否为旧版/方法对比数据；确认前不合并、不用于合格判定。",
    },
    {
        "category": "灰分-标签",
        "file": "8610-8615管件.xlsx",
        "sheet": "灰分",
        "finding": "管件工作簿的灰分表只有“7551-160”，没有8610-8614管件编号；无法确认是管材复测、模板拷贝还是管件样品误标。",
        "evidence": "4个重复，均值0.0699%，数值与7551-160另一组不同。",
        "action": "确认样品来源后再决定是否纳入；当前不进入管件统计。",
    },
    {
        "category": "灰分-平均",
        "file": "8379-8383管.xlsx; 8610-8615管件.xlsx",
        "sheet": "灰分",
        "finding": "8379-110(5取3)、8380-75(4取3)、8381-50(5取3)以及管件表7551-160(4取3)的均值只取前3个重复。",
        "evidence": "8379-110全部5个均值0.1379%，记录0.1547%等于前3个均值；8380-75全部4个均值0.6223%，记录0.7100%等于前3个。",
        "action": "确认3个平行样是否为标准规定；未采用的额外值应保留并标注，不应静默丢弃。",
    },
    {
        "category": "灰分-修约",
        "file": "7551-7556管.xlsx",
        "sheet": "灰分",
        "finding": "当前7551版本的灰分均值和修约已按3个重复正确计算（0.060%、0.056%、0.099%等），上一版的0/0.10修约问题已消除。",
        "evidence": "7551-160 0.0599→0.06；7552-25 0.0557→0.06；7552-50 0.0989→0.10。",
        "action": "保留该版本；仍建议规定低于报告限时写“<LOD/未检出”，不要写0。",
    },
    {
        "category": "灰分-离群/污染",
        "file": "8379-8383管.xlsx",
        "sheet": "灰分",
        "finding": "8380-75四个重复中有1.429%异常高值（其余约0.34-0.36%），且均值取前3个（含该异常值），第4个0.359%被排除。",
        "evidence": "记录均值0.710%等于前3个（0.344+1.429+0.356）的均值，而非全部4个（0.622%）。",
        "action": "检查该异常值是否污染/灰化不完全；先定异常值规则再决定取舍。",
    },
    {
        "category": "灰分-坩埚/称样量混杂",
        "file": "7551-7556管.xlsx",
        "sheet": "灰分",
        "finding": "7551-160-石英组同时把称样量从约10 g降到约2.2-2.5 g，无法区分坩埚材质与称样量效应。",
        "evidence": "石英组均值0.427%，瓷坩埚组0.060%；按GB/T 13663.2-2018的≤0.1%限值，石英组会判不合格。多因素同时变化。",
        "action": "前瞻试验用同一均匀子样配对比较，分开称样量与坩埚。",
    },
    {
        "category": "灰分-标准限值",
        "file": "7551-7556管.xlsx; 8379-8383管.xlsx",
        "sheet": "灰分",
        "finding": "GB/T 13663.2-2018要求灰分≤0.1%。7551当前除石英组外为0.036—0.099%，其中7552-50（0.099%）、7555-225（0.091%）、7554-110（0.085%）靠近限值；8379-8383多数在0.14—0.62%，超过限值。",
        "evidence": "标准限值来自GB/T 13663.2-2018；7551与8379可能是不同批次/产品，需确认适用性。",
        "action": "主课题把0.1%作为判定限值；先确认8379-8383是否同一产品/同一标准，再决定是否纳入。",
    },
    {
        "category": "回缩率-公式范围",
        "file": "7551-7556管.xlsx",
        "sheet": "纵向回缩率",
        "finding": "7551-160和7555-225各有24个测量值，但“平均值/最大值”只统计第32-43行（12个值），漏掉前12个。",
        "evidence": "7555-225全部24个均值1.3529%，记录1.3208%；最大值全部1.85%，记录1.64%。7551-160全部均值1.3275%，记录1.4225%。",
        "action": "修正AVERAGEA/MAX范围到全部24个值；本研究统计使用重算值并报告差异。",
    },
    {
        "category": "回缩率-列序",
        "file": "7551-7556管.xlsx; 8379-8383管.xlsx",
        "sheet": "纵向回缩率",
        "finding": "L0/L1列序在不同块中相反：7552/7553块中L0<L1（原长100在L1），8379-8383块中L0>L1（原长100在L0）；公式分母也随之变化。",
        "evidence": "7552-25 L0=98.44,L1=100，公式除以L1；8379-110 L0=100,L1=98.04，公式除以L0。",
        "action": "统一“试验前长度”列名和公式；本表以max(L0,L1)作为原长重算，并保留列序标记。",
    },
    {
        "category": "回缩率-编号",
        "file": "7551-7556管.xlsx",
        "sheet": "纵向回缩率",
        "finding": "回缩率表有7553-110*6.6，而尺寸/静液压表使用7554-110*6.6；缺少7554-110回缩率记录。",
        "evidence": "同一规格6.6 mm壁厚在不同表中编号不一致。",
        "action": "确认是否为7554-110笔误；确认前该行只作“待核对”。",
    },
    {
        "category": "伸长率-表头/公式",
        "file": "7551-7556管.xlsx",
        "sheet": "断裂伸长率",
        "finding": "B列表头与数值含义不一致：7552-25表头写“L-L0”但B存的是L；7551-160表头写“L”但B存L；7552-50缺表头。记录百分比可反推实际模式。",
        "evidence": "7552-25 A=25,B=151.9,记录507.6=(B-A)/A；7554 A=50,B=196.95,记录393.9=B/A；7552-50 A=25,B=145.4,记录581.6=B/A。",
        "action": "统一记录“标距、B是L还是L-L0、速度”；本表按记录百分比反推模式重算。",
    },
    {
        "category": "伸长率-删失/空状态",
        "file": "7551-7556管.xlsx; 8379-8383管.xlsx",
        "sheet": "断裂伸长率",
        "finding": "多处“未断裂”被记录为百分比；7551-160有两行状态为空；7554-110、7555-225、8379-110各3-5个“未断裂”。",
        "evidence": "“未断裂”不是断裂伸长率，而是试验终点/删失。",
        "action": "按删失数据记录；报告中不作普通均值比较，或明确标注终点值。",
    },
    {
        "category": "伸长率-重复值",
        "file": "7551-7556管.xlsx",
        "sheet": "断裂伸长率",
        "finding": "7554-110与7555-225共享B=279.1/237.6及百分比558.2/475.2；可能是拷贝或巧合。",
        "evidence": "两样品不同规格却有两组完全相同的数值。",
        "action": "核对原始记录；确认前不作跨样品结论。",
    },
    {
        "category": "伸长率-速度",
        "file": "7551-7556管.xlsx; 8379-8383管.xlsx",
        "sheet": "断裂伸长率",
        "finding": "试验速度/标距不一致：25/50/100 mm/min，标距25/50 mm；7555-225还列了25或10 mm/min两种；7552-50缺速度。",
        "evidence": "不同规格使用了不同试验条件。",
        "action": "跨规格比较前先分层；确认标准要求的速度/标距，补齐记录。",
    },
    {
        "category": "尺寸-超上限",
        "file": "7551-7556管.xlsx",
        "sheet": "尺寸",
        "finding": "按表内规格范围，7553-75的8个外径75.7-76.0 mm全部超过75.5 mm上限；7556-50的8个外径50.5 mm全部超过50.4 mm上限。",
        "evidence": "表内规格范围75-75.5、50-50.4；需确认标准/合同/测量条件。",
        "action": "核对规格来源和测量方法；若确认，作为质量诊断案例，但先排除记录错误。",
    },
    {
        "category": "尺寸-数值量级",
        "file": "8610-8615管件.xlsx",
        "sheet": "尺寸",
        "finding": "8613 90*32的“主体壁厚32”有一个325 mm的值，其余约3.0-3.4 mm，疑似3.25 mm笔误。",
        "evidence": "该值比同组大两个数量级。",
        "action": "核对原始记录；不要自动修正，保留异常标记。",
    },
    {
        "category": "尺寸-规格缺失",
        "file": "7551-7556管.xlsx; 8379-8383管.xlsx",
        "sheet": "尺寸",
        "finding": "7556-50壁厚无规格范围；8379-8383尺寸表只有外径范围和壁厚单个公差，没有实测值，也没有完整壁厚范围。",
        "evidence": "无法对壁厚作合格判定。",
        "action": "补齐产品标准/合同规格和实测值；否则只作描述性统计。",
    },
    {
        "category": "炭黑/密度-标签",
        "file": "数据记录7449~F7453.xlsx",
        "sheet": "炭黑; 密度",
        "finding": "7449-7453的“双光/双糙 1.5/2 mm”与“管”样品含义未说明；它们可能是对比样品/工艺样品，不一定是同一批次产品。",
        "evidence": "炭黑1.2-3.7%、密度0.949-0.971，差异很大。",
        "action": "确认样品类型与制备条件；在确认前只作线索，不当作PE给水管材总体。",
    },
    {
        "category": "MFR-样本量",
        "file": "8610-8615管件.xlsx",
        "sheet": "MFR",
        "finding": "只有8612 63*32一个管件有MFR记录，无法评估批内/批间变异。",
        "evidence": "1个样品、3次称量。",
        "action": "如需研究MFR，先补至少10-20个管件/批次。",
    },
    {
        "category": "文件完整性",
        "file": "8610-8615管件.xlsx",
        "sheet": "全部",
        "finding": "文件名含8610-8615，但工作表只出现8610-8614，缺8615；各表标题与表内数据也有错位。",
        "evidence": "管件尺寸块只到8614；灰分表标题为7551-160。",
        "action": "核对是否漏录8615或文件命名错误。",
    },
    {
        "category": "空坩埚",
        "file": "空坩埚质量.xlsx",
        "sheet": "Sheet1",
        "finding": "15个坩埚皮重记录可用于空白/皮重波动评估，但未与各灰分称量行建立坩埚编号对应关系。",
        "evidence": "灰分表只记录皮重数值，没有坩埚编号。",
        "action": "前瞻试验记录坩埚ID，建立皮重与空白的追溯。",
    },
]
findings_df = pd.DataFrame(findings)
write(findings_df, "data_audit_findings.csv")

# ---------------------------------------------------------------------------
# compact JSON for the report
# ---------------------------------------------------------------------------
stats = {
    "counts": {
        "files": 5,
        "workbooks_with_pipe_tests": 4,
        "ash_replicates": int(len(ash)),
        "ash_blocks": int(len(ash_blocks)),
        "dimension_measurements": int(len(dim)),
        "dimension_spec_rows": int(len(read("dimension_specs.csv"))),
        "reversion_measurements": int(len(rev)),
        "hydrostatic_specimens": int(len(hyd)),
        "elongation_measurements": int(len(elong)),
        "carbon_black_replicates": int(len(cb)),
        "density_replicates": int(len(dens)),
        "crucible_tare": int(len(tare)),
    },
    "ash": {
        "pipe_primary_blocks": int((ash_summary["analysis_set"] == "pipe_primary").sum()),
        "duplicate_formula_error_blocks": int((ash_summary["analysis_set"] == "duplicate_formula_error").sum()),
        "conflicting_legacy_blocks": int((ash_summary["analysis_set"] == "conflicting_legacy").sum()),
        "mislabeled_retest_blocks": int((ash_summary["analysis_set"] == "mislabeled_retest").sum()),
        "blocks_with_mean_subset": int(ash_summary["flag_mean_uses_subset"].sum()),
        "blocks_with_rounding_mismatch": int(ash_summary["flag_rounding_mismatch"].sum()),
        "round_pair_ratios": ash_round_pairs[ash_round_pairs["comparison_type"] == "round"][["sample_id", "a_round_seq", "b_round_seq", "ratio_b_over_a"]].to_dict("records"),
        "crucible_pair_ratios": ash_round_pairs[ash_round_pairs["comparison_type"] == "crucible"][["sample_id", "a_variant", "b_variant", "ratio_b_over_a"]].to_dict("records"),
        "location_pair_ratios": ash_round_pairs[ash_round_pairs["comparison_type"] == "location"][["sample_id", "a_variant", "b_variant", "ratio_b_over_a"]].to_dict("records"),
        "version_pairs": version_pairs.to_dict("records"),
    },
    "reversion": {
        "blocks_with_partial_summary_range": int(rev_summary["flag_mean_excludes_first_group"].sum()),
        "n_blocks": int(len(rev_summary)),
        "min_mean_pct": float(rev_summary["mean_all"].min()),
        "max_mean_pct": float(rev_summary["mean_all"].max()),
        "sdr_vs_mean": rev_summary[["sample_id", "SDR", "mean_all"]].sort_values("SDR").to_dict("records"),
    },
    "dimension": {
        "all_od_above_spec": dim_agg.loc[dim_agg["flag_all_od_above_spec"], ["sample_id", "round_seq", "feature", "n", "min_mm", "max_mm", "spec_low", "spec_high"]].to_dict("records"),
        "wall_gt_50": dim_agg.loc[dim_agg["flag_wall_gt_50mm"], ["sample_id", "feature", "min_mm", "max_mm"]].to_dict("records"),
    },
    "elongation": {
        "cross_sample_duplicate_groups": int(len(dup_groups)),
        "duplicate_sample_ids": dup_groups["sample_ids"].tolist(),
        "n_censored_rows": int(elong["censored_not_broken"].sum()),
        "n_blank_status_rows": int((elong["status"] == "").sum()),
    },
    "hydrostatic": {
        "n_specimens": int(len(hyd)),
        "all_survived_100h": bool((hyd["result"] == "survived_100h").all()),
        "max_abs_pressure_diff_mpa": float(np.nanmax(np.abs(hyd["pressure_diff_mpa"]))),
    },
    "carbon_black_density": {
        "n_samples": int(len(cb_density)),
        "pearson_r": r,
        "r2": r2,
        "slope_density_per_pct_cb": float(slope),
        "intercept": float(intercept),
        "samples": cb_density.to_dict("records"),
    },
    "tare": {
        "n": int(len(tare)),
        "cv_pct_by_volume": tare_summary[["volume_ml", "n", "mean_g", "cv_pct"]].to_dict("records"),
    },
    "findings_count": int(len(findings_df)),
}
with open(OUT / "summary_stats.json", "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2, default=str)

print(json.dumps(stats, ensure_ascii=False, indent=2, default=str))
