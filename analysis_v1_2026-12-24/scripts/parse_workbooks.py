# -*- coding: utf-8 -*-
"""
Read-only parser for the PE pipe inspection workbooks.

The source .xlsx files are never modified.  Every output row keeps the
source file/sheet/row/column so that a result can be traced back to the
original record.
"""
from __future__ import annotations

import re
from collections import Counter, defaultdict
from decimal import Decimal, ROUND_HALF_DOWN
from pathlib import Path

import numpy as np
import pandas as pd
import openpyxl

ROOT = Path(r"D:\质检院\research")
DATA = ROOT / "实验数据"
OUT = ROOT / "analysis" / "data"
TIDY = OUT / "tidy"
AUDIT = OUT / "audit"
for _p in (TIDY, AUDIT):
    _p.mkdir(parents=True, exist_ok=True)

FILES = {
    "pipe_7551_7556": DATA / "7551-7556管.xlsx",
    "pipe_8379_8383": DATA / "8379-8383管.xlsx",
    "fittings_8610_8615": DATA / "8610-8615管件.xlsx",
    "record_7449_7453": DATA / "数据记录7449~F7453.xlsx",
    "crucible_tare": DATA / "空坩埚质量.xlsx",
}


# ---------------------------------------------------------------------------
# generic helpers
# ---------------------------------------------------------------------------
def text(v) -> str:
    if v is None:
        return ""
    return str(v).strip()


def number(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def round_half_down(x: float, ndigits: int) -> float | None:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return None
    q = Decimal("1").scaleb(-ndigits)
    return float(Decimal(str(x)).quantize(q, rounding=ROUND_HALF_DOWN))


def parse_sample_label(label: str):
    """Return (base_id, variant) from labels such as 7551-160-石英."""
    label = re.sub(r"\s+", " ", str(label)).strip()
    m = re.search(r"[（(]([^）)]+)[）)]$", label)
    if m:
        return label[: m.start()].strip(), m.group(1).strip()
    for suffix in ("-石英", "-石英坩埚"):
        if label.endswith(suffix):
            return label[: -len(suffix)].strip(), "石英"
    return label, ""


def parse_nominal_pair(label: str):
    """Parse 7552-25*2.3 or 8610 63*50 into two numeric nominal values."""
    m = re.search(r"(\d+(?:\.\d+)?)\s*[*×xX]\s*(\d+(?:\.\d+)?)", str(label))
    if not m:
        return None, None
    return float(m.group(1)), float(m.group(2))


def find_label_cell(ws, top: int, bottom: int, left: int, right: int, label: str):
    for r in range(top, bottom + 1):
        for c in range(left, right + 1):
            if text(ws.cell(r, c).value) == label:
                return r, c
    return None


def first_number_to_right(ws, row: int, col: int, end_col: int):
    for c in range(col + 1, end_col + 1):
        v = number(ws.cell(row, c).value)
        if v is not None:
            return v, c
    return None, None


def sheet_inventory():
    rows = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
        for ws in wb.worksheets:
            rows.append(
                {
                    "file_key": key,
                    "file_name": path.name,
                    "sheet": ws.title,
                    "max_row": ws.max_row,
                    "max_column": ws.max_column,
                }
            )
        wb.close()
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# ash
# ---------------------------------------------------------------------------
def parse_ash():
    replicate_rows = []
    block_rows = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.title != "灰分":
                continue
            product_type = "fitting" if key == "fittings_8610_8615" else "pipe"
            block_seq = Counter()
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    label = text(ws.cell(r, c).value)
                    if not label or not re.search(r"\d", label):
                        continue
                    # A real block starts with a sample label followed by
                    # the 空坩埚 label on the next row.
                    if text(ws.cell(r + 1, c).value) != "空坩埚":
                        continue
                    # Find the next block to the right in the same row.  The
                    # current block ends just before it.
                    next_block_col = ws.max_column + 1
                    for cc in range(c + 1, ws.max_column + 1):
                        v2 = text(ws.cell(r, cc).value)
                        if v2 and re.search(r"\d", v2) and text(ws.cell(r + 1, cc).value) == "空坩埚":
                            next_block_col = cc
                            break
                    # Use any column with an actual crucible mass.  This keeps
                    # an un-numbered extra column (e.g. 7555-225 second block
                    # where the 4th column is headed "new").
                    rep_cols = [
                        cc
                        for cc in range(c + 1, next_block_col)
                        if number(ws.cell(r + 1, cc).value) is not None
                    ]
                    if not rep_cols:
                        continue

                    base_id, variant = parse_sample_label(label)
                    block_seq[(key, ws.title, base_id)] += 1
                    round_seq = block_seq[(key, ws.title, base_id)]

                    # "new" may be written to the right of the header.
                    round_label = "unspecified"
                    for cc in range(c + len(rep_cols) + 1, min(c + len(rep_cols) + 5, ws.max_column) + 1):
                        if "new" in text(ws.cell(r, cc).value).lower():
                            round_label = "new"
                            break

                    block_left = c
                    block_right = c + len(rep_cols) + 4
                    block_bottom = min(r + 12, ws.max_row)

                    mean_cell = find_label_cell(ws, r + 1, block_bottom, block_left, block_right, "平均")
                    round_cell = find_label_cell(ws, r + 1, block_bottom, block_left, block_right, "修约")
                    mean_recorded = None
                    round_recorded = None
                    if mean_cell:
                        mean_recorded, _ = first_number_to_right(ws, mean_cell[0], mean_cell[1], block_right)
                    if round_cell:
                        round_recorded, _ = first_number_to_right(ws, round_cell[0], round_cell[1], block_right)

                    # Locate the four mass rows once.
                    mass_rows = {}
                    for name in ("空坩埚", "空坩埚+试样", "试样", "坩埚+灰分", "灰分(%)"):
                        cell = find_label_cell(ws, r + 1, block_bottom, block_left, block_right, name)
                        mass_rows[name] = cell

                    reps = []
                    for j, col in enumerate(rep_cols, start=1):
                        def get(name):
                            cell = mass_rows.get(name)
                            if not cell:
                                return None
                            return number(ws.cell(cell[0], col).value)

                        empty = get("空坩埚")
                        empty_sample = get("空坩埚+试样")
                        sample_mass_recorded = get("试样")
                        crucible_ash = get("坩埚+灰分")
                        ash_pct_recorded = get("灰分(%)")

                        sample_mass_calc = (
                            empty_sample - empty
                            if empty_sample is not None and empty is not None
                            else np.nan
                        )
                        ash_mass_calc = (
                            crucible_ash - empty
                            if crucible_ash is not None and empty is not None
                            else np.nan
                        )
                        ash_pct_calc = (
                            ash_mass_calc / sample_mass_calc * 100
                            if sample_mass_calc and not np.isnan(sample_mass_calc)
                            else np.nan
                        )
                        ash_pct_calc_using_empty = (
                            ash_mass_calc / empty * 100
                            if empty
                            else np.nan
                        )
                        reps.append(ash_pct_calc)

                        replicate_rows.append(
                            {
                                "file_key": key,
                                "file_name": path.name,
                                "sheet": ws.title,
                                "product_type": product_type,
                                "sample_id": base_id,
                                "sample_label": label,
                                "variant": variant,
                                "round_seq": round_seq,
                                "round_label": round_label,
                                "replicate": j,
                                "block_row": r,
                                "block_col": c,
                                "source_row": mass_rows["空坩埚"][0] if mass_rows.get("空坩埚") else None,
                                "source_col": col,
                                "replicate_header": ws.cell(r, col).value,
                                "crucible_mass_g": empty,
                                "crucible_plus_sample_g": empty_sample,
                                "sample_mass_recorded_g": sample_mass_recorded,
                                "sample_mass_calc_g": sample_mass_calc,
                                "crucible_plus_ash_g": crucible_ash,
                                "ash_mass_calc_g": ash_mass_calc,
                                "ash_pct_recorded": ash_pct_recorded,
                                "ash_pct_calc": ash_pct_calc,
                                "ash_pct_calc_using_empty": ash_pct_calc_using_empty,
                                "mass_balance_diff_g": (
                                    sample_mass_calc - sample_mass_recorded
                                    if sample_mass_recorded is not None
                                    else np.nan
                                ),
                                "ash_value_diff_pct": (
                                    ash_pct_calc - ash_pct_recorded
                                    if ash_pct_recorded is not None
                                    else np.nan
                                ),
                            }
                        )

                    reps = [x for x in reps if x is not None and not np.isnan(x)]
                    mean_all = float(np.mean(reps)) if reps else None
                    mean_matches = "missing"
                    if mean_recorded is not None and reps:
                        candidates = {
                            "all": mean_all,
                            "first_3": float(np.mean(reps[:3])) if len(reps) >= 3 else None,
                            "first_4": float(np.mean(reps[:4])) if len(reps) >= 4 else None,
                        }
                        mean_matches = "other"
                        for name, val in candidates.items():
                            if val is not None and abs(mean_recorded - val) <= 2e-4:
                                mean_matches = name
                                break
                    rounded_calc_all = round_half_down(mean_all, 2) if mean_all is not None else None
                    rounded_calc_from_recorded = (
                        round_half_down(mean_recorded, 2)
                        if mean_recorded is not None
                        else None
                    )
                    wrong_denominator = 0
                    for row in replicate_rows:
                        if (
                            row["file_key"] == key
                            and row["sheet"] == ws.title
                            and row["sample_label"] == label
                            and row["round_seq"] == round_seq
                            and row["ash_pct_recorded"] is not None
                            and row["ash_pct_calc_using_empty"] is not None
                            and abs(row["ash_pct_recorded"] - row["ash_pct_calc_using_empty"]) < 1e-4
                        ):
                            wrong_denominator += 1
                    block_rows.append(
                        {
                            "file_key": key,
                            "file_name": path.name,
                            "sheet": ws.title,
                            "product_type": product_type,
                            "sample_id": base_id,
                            "sample_label": label,
                            "variant": variant,
                            "round_seq": round_seq,
                            "round_label": round_label,
                            "n_replicates": len(reps),
                            "block_row": r,
                            "block_col": c,
                            "mean_calc": mean_all,
                            "mean_recorded": mean_recorded,
                            "mean_matches": mean_matches,
                            "rounded_calc_all_2dp": rounded_calc_all,
                            "rounded_calc_from_recorded_mean_2dp": rounded_calc_from_recorded,
                            "rounded_recorded": round_recorded,
                            "flag_mean_uses_subset": mean_matches in {"first_3", "first_4", "other"},
                            "flag_rounding_mismatch": (
                                rounded_calc_from_recorded is not None
                                and round_recorded is not None
                                and abs(rounded_calc_from_recorded - round_recorded) > 1e-9
                            ),
                            "n_matching_wrong_denominator": wrong_denominator,
                            "flag_recorded_uses_empty_mass_denominator": wrong_denominator == len(reps),
                        }
                    )
        wb.close()
    return pd.DataFrame(replicate_rows), pd.DataFrame(block_rows)


# ---------------------------------------------------------------------------
# dimensions
# ---------------------------------------------------------------------------
DIM_FEATURE_WORDS = ("外径", "内径", "壁厚", "插入深度")


def parse_spec_text(spec_text: str):
    """Best-effort parse of a specification cell such as 160-161 or >=4.64."""
    spec_text = text(spec_text)
    if not spec_text:
        return None, None, None, None
    parts = [p.strip() for p in spec_text.split("|") if p.strip()]
    # Prefer an explicit lower-bound expression such as >=3.0*0.8=2.4.
    for part in parts:
        m = re.search(r"(>=|≥|<=|≤).*=\s*(\d+(?:\.\d+)?)", part)
        if m:
            rel = ">=" if m.group(1) in {">=", "≥"} else "<="
            val = float(m.group(2))
            return (val, None, rel, part) if rel == ">=" else (None, val, rel, part)
    # Prefer a range over a bare tolerance value such as 1.1 | 8.4-10.6.
    for part in parts:
        m = re.search(r"(\d+(?:\.\d+)?)\s*[-~至]\s*(\d+(?:\.\d+)?)", part)
        if m:
            return float(m.group(1)), float(m.group(2)), "-", part
    for part in parts:
        m = re.search(r"(>=|≥|<=|≤)\s*(\d+(?:\.\d+)?)", part)
        if m:
            rel = ">=" if m.group(1) in {">=", "≥"} else "<="
            val = float(m.group(2))
            return (val, None, rel, part) if rel == ">=" else (None, val, rel, part)
    for part in parts:
        m = re.fullmatch(r"(\d+(?:\.\d+)?)", part)
        if m:
            return float(m.group(1)), float(m.group(1)), "=", part
    return None, None, None, None


def parse_dimensions():
    measurements = []
    specs = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.title != "尺寸":
                continue
            product_type = "fitting" if key == "fittings_8610_8615" else "pipe"
            block_seq = Counter()
            for r in range(1, ws.max_row + 1):
                label = text(ws.cell(r, 1).value)
                if not label or not re.search(r"\d", label):
                    continue
                if not any(word in text(ws.cell(r + 1, 1).value) for word in DIM_FEATURE_WORDS):
                    continue
                header_vals = [number(ws.cell(r, cc).value) for cc in range(2, 10)]
                header_ok = (
                    sum(v is not None for v in header_vals) >= 3
                    and all(
                        v is None or (abs(v - round(v)) < 1e-9 and 1 <= v <= 8)
                        for v in header_vals
                    )
                )
                if not header_ok:
                    continue
                base_id, variant = parse_sample_label(label)
                block_seq[(key, ws.title, base_id)] += 1
                round_seq = block_seq[(key, ws.title, base_id)]
                round_label = "new" if "new" in " ".join(
                    text(ws.cell(r, c).value).lower() for c in range(2, ws.max_column + 1)
                ) else "unspecified"
                nominal_1, nominal_2 = parse_nominal_pair(label)
                for rr in range(r + 1, ws.max_row + 1):
                    feature = text(ws.cell(rr, 1).value)
                    if not feature:
                        break
                    if not any(word in feature for word in DIM_FEATURE_WORDS):
                        break
                    # numeric measurements in columns B-I (2-9)
                    for cc in range(2, min(10, ws.max_column + 1)):
                        val = number(ws.cell(rr, cc).value)
                        if val is None:
                            continue
                        spec_parts = [
                            text(ws.cell(rr, x).value)
                            for x in range(10, ws.max_column + 1)
                            if text(ws.cell(rr, x).value)
                        ]
                        spec_text = " | ".join(spec_parts)
                        low, high, relation, spec_used = parse_spec_text(spec_text)
                        measurements.append(
                            {
                                "file_key": key,
                                "file_name": path.name,
                                "sheet": ws.title,
                                "product_type": product_type,
                                "sample_id": base_id,
                                "sample_label": label,
                                "variant": variant,
                                "round_seq": round_seq,
                                "round_label": round_label,
                                "nominal_1": nominal_1,
                                "nominal_2": nominal_2,
                                "feature": feature,
                                "feature_kind": next(
                                    (w for w in DIM_FEATURE_WORDS if w in feature), ""
                                ),
                                "feature_nominal_mm": (
                                    float(m.group(1))
                                    if (m := re.search(r"(\d+(?:\.\d+)?)\s*$", feature))
                                    else None
                                ),
                                "measurement_index": cc - 1,
                                "value_mm": val,
                                "spec_text": spec_text,
                                "spec_low": low,
                                "spec_high": high,
                                "spec_relation": relation,
                                "source_row": rr,
                                "source_col": cc,
                            }
                        )
                    spec_parts = [
                        text(ws.cell(rr, x).value)
                        for x in range(10, ws.max_column + 1)
                        if text(ws.cell(rr, x).value)
                    ]
                    spec_text = " | ".join(spec_parts)
                    low, high, relation, spec_used = parse_spec_text(spec_text)
                    specs.append(
                        {
                            "file_key": key,
                            "file_name": path.name,
                            "sheet": ws.title,
                            "product_type": product_type,
                            "sample_id": base_id,
                            "sample_label": label,
                            "variant": variant,
                            "round_seq": round_seq,
                            "round_label": round_label,
                            "feature": feature,
                            "spec_text": spec_text,
                            "spec_low": low,
                            "spec_high": high,
                            "spec_relation": relation,
                            "source_row": rr,
                        }
                    )
        wb.close()
    return pd.DataFrame(measurements), pd.DataFrame(specs)


# ---------------------------------------------------------------------------
# longitudinal reversion
# ---------------------------------------------------------------------------
def parse_reversion():
    rows = []
    block_rows = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.title != "纵向回缩率":
                continue
            for r in range(1, ws.max_row + 1):
                for c in range(1, ws.max_column + 1):
                    label = text(ws.cell(r, c).value)
                    if not label or "*" not in label or not re.search(r"\d", label):
                        continue
                    if text(ws.cell(r + 1, c).value) != "试样编号":
                        continue
                    base_id, variant = parse_sample_label(label)
                    nominal_1, nominal_2 = parse_nominal_pair(label)
                    last_group = None
                    measurement_in_group = Counter()
                    block_records = []
                    for rr in range(r + 2, ws.max_row + 1):
                        group = text(ws.cell(rr, c).value)
                        if group:
                            last_group = group
                        l0 = number(ws.cell(rr, c + 1).value)
                        l1 = number(ws.cell(rr, c + 2).value)
                        if l0 is None or l1 is None:
                            # Summary rows (平均值/最大值) or the empty 3rd group.
                            if last_group:
                                break
                            continue
                        if last_group is None:
                            last_group = "unspecified"
                        # A new block starts when the next row is another
                        # 试样编号 header; the data loop will stop naturally.
                        measurement_in_group[last_group] += 1
                        original = max(l0, l1)
                        after = min(l0, l1)
                        calc = abs(l0 - l1) / original * 100 if original else np.nan
                        delta_recorded = number(ws.cell(rr, c + 3).value)
                        rev_recorded = number(ws.cell(rr, c + 4).value)
                        rec = {
                            "file_key": key,
                            "file_name": path.name,
                            "sheet": ws.title,
                            "product_type": "pipe",
                            "sample_id": base_id,
                            "sample_label": label,
                            "variant": variant,
                            "nominal_od_mm": nominal_1,
                            "nominal_wall_mm": nominal_2,
                            "group": last_group,
                            "measurement_index": measurement_in_group[last_group],
                            "L0_recorded": l0,
                            "L1_recorded": l1,
                            "original_length_mm": original,
                            "after_length_mm": after,
                            "delta_recorded": delta_recorded,
                            "reversion_recorded_pct": rev_recorded,
                            "reversion_calc_pct": calc,
                            "original_column": "L0" if l0 >= l1 else "L1",
                            "column_order": "L0>=L1" if l0 >= l1 else "L0<L1",
                            "source_row": rr,
                            "source_col": c + 1,
                        }
                        rec["delta_diff_mm"] = (
                            abs(l0 - l1) - delta_recorded
                            if delta_recorded is not None
                            else np.nan
                        )
                        rec["reversion_diff_pct"] = (
                            calc - rev_recorded
                            if rev_recorded is not None
                            else np.nan
                        )
                        block_records.append(rec)
                        rows.append(rec)

                    # Capture the block's summary rows.
                    recorded_mean = None
                    recorded_max = None
                    for rr in range(r + 2, min(ws.max_row, r + 80) + 1):
                        lab = text(ws.cell(rr, c + 3).value)
                        if lab == "平均值" and recorded_mean is None:
                            recorded_mean = number(ws.cell(rr, c + 4).value)
                        if lab == "最大值" and recorded_max is None:
                            recorded_max = number(ws.cell(rr, c + 4).value)
                        if recorded_mean is not None and recorded_max is not None:
                            break
                    if block_records:
                        vals = [x["reversion_calc_pct"] for x in block_records]
                        mean_last_12 = float(np.mean(vals[-12:])) if len(vals) >= 12 else None
                        mean_first_12 = float(np.mean(vals[:12])) if len(vals) >= 12 else None
                        excludes_first_group = (
                            len(vals) > 12
                            and recorded_mean is not None
                            and mean_last_12 is not None
                            and abs(mean_last_12 - recorded_mean) <= 0.005
                        )
                        block_rows.append(
                            {
                                "file_key": key,
                                "sample_label": label,
                                "sample_id": base_id,
                                "nominal_od_mm": nominal_1,
                                "nominal_wall_mm": nominal_2,
                                "n": len(block_records),
                                "groups": len({x["group"] for x in block_records}),
                                "mean_calc_pct": float(np.mean(vals)),
                                "mean_first_12_calc_pct": mean_first_12,
                                "mean_last_12_calc_pct": mean_last_12,
                                "mean_recorded_pct": recorded_mean,
                                "max_calc_pct": float(np.max(vals)),
                                "max_recorded_pct": recorded_max,
                                "n_L0_original": sum(x["original_column"] == "L0" for x in block_records),
                                "n_L1_original": sum(x["original_column"] == "L1" for x in block_records),
                                "flag_mixed_column_order": len({x["original_column"] for x in block_records}) > 1,
                                "flag_mean_diff": (
                                    recorded_mean is not None
                                    and abs(float(np.mean(vals)) - recorded_mean) > 0.005
                                ),
                                "flag_mean_excludes_first_group": excludes_first_group,
                                "flag_max_diff": (
                                    recorded_max is not None
                                    and abs(float(np.max(vals)) - recorded_max) > 0.005
                                ),
                            }
                        )
        wb.close()
    return pd.DataFrame(rows), pd.DataFrame(block_rows)


# ---------------------------------------------------------------------------
# hydrostatic
# ---------------------------------------------------------------------------
def parse_hydrostatic():
    rows = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.title != "静液压":
                continue
            for r in range(1, ws.max_row + 1):
                label = text(ws.cell(r, 1).value)
                if not label or "*" not in label or not re.search(r"\d", label):
                    continue
                if text(ws.cell(r + 1, 1).value) != "设备":
                    continue
                base_id, variant = parse_sample_label(label)
                nominal_1, nominal_2 = parse_nominal_pair(label)
                for rr in range(r + 2, ws.max_row + 1):
                    equipment = text(ws.cell(rr, 1).value)
                    if not equipment:
                        break
                    # A new block starts when the next row is a sample label.
                    if "*" in equipment and re.search(r"\d", equipment):
                        break
                    vals = [number(ws.cell(rr, cc).value) for cc in range(2, 9)]
                    if all(v is None for v in vals):
                        break
                    free_length, od, e_min, ring_stress, precondition, duration, pressure = vals
                    pressure_calc = (
                        2 * ring_stress * e_min / (od - e_min)
                        if None not in (ring_stress, e_min, od) and od != e_min
                        else np.nan
                    )
                    rows.append(
                        {
                            "file_key": key,
                            "file_name": path.name,
                            "sheet": ws.title,
                            "product_type": "pipe",
                            "sample_id": base_id,
                            "sample_label": label,
                            "variant": variant,
                            "nominal_od_mm": nominal_1,
                            "nominal_wall_mm": nominal_2,
                            "specimen_id": f"{base_id}-{equipment}",
                            "equipment": equipment,
                            "free_length_mm": free_length,
                            "specimen_od_mm": od,
                            "min_wall_mm": e_min,
                            "ring_stress_mpa": ring_stress,
                            "precondition_h": precondition,
                            "test_duration_h": duration,
                            "test_pressure_recorded_mpa": pressure,
                            "test_pressure_calc_mpa": pressure_calc,
                            "pressure_diff_mpa": (
                                pressure - pressure_calc
                                if pressure is not None and not np.isnan(pressure_calc)
                                else np.nan
                            ),
                            "pressure_ratio_recorded_to_calc": (
                                pressure / pressure_calc
                                if pressure is not None and pressure_calc
                                else np.nan
                            ),
                            "result": (
                                "survived_100h"
                                if duration is not None and duration >= 100
                                else "unknown"
                            ),
                            "failure_mode_recorded": "",
                            "source_row": rr,
                            "source_col": 1,
                        }
                    )
        wb.close()
    return pd.DataFrame(rows)


# ---------------------------------------------------------------------------
# elongation at break
# ---------------------------------------------------------------------------
def parse_elongation():
    rows = []
    block_rows = []
    for key, path in FILES.items():
        wb = openpyxl.load_workbook(path, data_only=True)
        for ws in wb.worksheets:
            if ws.title != "断裂伸长率":
                continue
            for r in range(1, ws.max_row + 1):
                label = text(ws.cell(r, 1).value)
                if not label or "*" not in label or not re.search(r"\d", label):
                    continue
                base_id, variant = parse_sample_label(label)
                nominal_1, nominal_2 = parse_nominal_pair(label)
                # The header may be one or more rows below the sample label
                # (or missing in one copied block).
                header_row = None
                for hr in range(r + 1, min(r + 6, ws.max_row) + 1):
                    if text(ws.cell(hr, 1).value) == "标线距离L0":
                        header_row = hr
                        break
                data_start = (header_row + 1) if header_row else (r + 1)
                b_header = text(ws.cell(header_row, 2).value) if header_row else ""
                speed_parts = []
                limit_parts = []
                for cc in range(6, ws.max_column + 1):
                    v = text(ws.cell(r, cc).value)
                    if "mm/min" in v:
                        speed_parts.append(v)
                    if ">=" in v or "≥" in v:
                        limit_parts.append(v)
                speed = " | ".join(dict.fromkeys(speed_parts)) if speed_parts else ""
                limit = " | ".join(dict.fromkeys(limit_parts)) if limit_parts else ""

                block_records = []
                for rr in range(data_start, ws.max_row + 1):
                    l0 = number(ws.cell(rr, 1).value)
                    bval = number(ws.cell(rr, 2).value)
                    if l0 is None or bval is None:
                        # Stop after the data block; summary rows have only D.
                        if block_records:
                            break
                        continue
                    status = text(ws.cell(rr, 3).value)
                    recorded = number(ws.cell(rr, 4).value)
                    header_mode = "extension" if "L-L0" in b_header else (
                        "final_length" if b_header == "L" else ""
                    )
                    # The B-column heading is not reliable across blocks
                    # (7552-25 says L-L0 but stores L).  Infer the mode from
                    # the recorded percentage whenever it is available.
                    ext = bval / l0 * 100
                    fin = (bval - l0) / l0 * 100
                    if recorded is not None:
                        mode = "extension" if abs(ext - recorded) <= abs(fin - recorded) else "final_length"
                    else:
                        mode = header_mode
                    extension = bval if mode == "extension" else bval - l0
                    final_length = l0 + bval if mode == "extension" else bval
                    calc = extension / l0 * 100 if l0 else np.nan
                    rec = {
                        "file_key": key,
                        "file_name": path.name,
                        "sheet": ws.title,
                        "product_type": "pipe",
                        "sample_id": base_id,
                        "sample_label": label,
                        "variant": variant,
                        "nominal_od_mm": nominal_1,
                        "nominal_wall_mm": nominal_2,
                        "replicate": len(block_records) + 1,
                        "gauge_length_mm": l0,
                        "B_value_mm": bval,
                        "B_role": mode,
                        "extension_mm": extension,
                        "final_length_mm": final_length,
                        "status": status,
                        "censored_not_broken": "未" in status,
                        "elongation_recorded_pct": recorded,
                        "elongation_calc_pct": calc,
                        "speed": speed,
                        "limit": limit,
                        "source_row": rr,
                        "source_col": 1,
                    }
                    rec["elongation_diff_pct"] = (
                        calc - recorded if recorded is not None else np.nan
                    )
                    block_records.append(rec)
                    rows.append(rec)
                if block_records:
                    # Summary mean may be in column D after the data rows.
                    mean_recorded = None
                    for rr in range(data_start + len(block_records), min(ws.max_row, data_start + len(block_records) + 8) + 1):
                        v = number(ws.cell(rr, 4).value)
                        if v is not None and ws.cell(rr, 1).value is None and ws.cell(rr, 2).value is None:
                            mean_recorded = v
                            break
                    vals = [x["elongation_calc_pct"] for x in block_records]
                    block_rows.append(
                        {
                            "file_key": key,
                            "sample_id": base_id,
                            "sample_label": label,
                            "n": len(block_records),
                            "speed": speed,
                            "limit": limit,
                            "gauge_length_mm": block_records[0]["gauge_length_mm"],
                            "mean_calc_pct": float(np.mean(vals)),
                            "mean_recorded_pct": mean_recorded,
                            "min_calc_pct": float(np.min(vals)),
                            "max_calc_pct": float(np.max(vals)),
                            "n_censored_not_broken": sum(x["censored_not_broken"] for x in block_records),
                            "n_blank_status": sum(not x["status"] for x in block_records),
                            "flag_mean_diff": (
                                mean_recorded is not None
                                and abs(float(np.mean(vals)) - mean_recorded) > 0.2
                            ),
                            "B_roles": " | ".join(sorted({x["B_role"] for x in block_records})),
                        }
                    )
        wb.close()
    return pd.DataFrame(rows), pd.DataFrame(block_rows)


# ---------------------------------------------------------------------------
# carbon black
# ---------------------------------------------------------------------------
def parse_carbon_black():
    rows = []
    blocks = []
    path = FILES["record_7449_7453"]
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["炭黑"]
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            label = text(ws.cell(r, c).value)
            if not label or not re.search(r"\d", label):
                continue
            if text(ws.cell(r + 1, c).value) != "空坩埚":
                continue
            rep_cols = [
                cc
                for cc in range(c + 1, ws.max_column + 1)
                if number(ws.cell(r + 1, cc).value) is not None
            ]
            if not rep_cols:
                continue
            base_id = text(re.match(r"[^（(]+", label).group(0)).strip() if re.match(r"[^（(]+", label) else label
            surface = ""
            thickness = None
            m = re.search(r"(双光|双糙)", label)
            if m:
                surface = m.group(1)
            m = re.search(r"(\d+(?:\.\d+)?)\s*mm", label)
            if m:
                thickness = float(m.group(1))
            label_cells = {}
            for name in (
                "空坩埚", "空坩埚+试样", "试样", "坩埚+炭黑+灰分",
                "坩埚+灰分", "炭黑", "炭黑含量(%)", "平均", "修约",
            ):
                cell = find_label_cell(ws, r + 1, min(r + 12, ws.max_row), c, c + len(rep_cols) + 4, name)
                if cell:
                    label_cells[name] = cell
            mean_cell = label_cells.get("平均")
            round_cell = label_cells.get("修约")
            mean_recorded = first_number_to_right(ws, mean_cell[0], mean_cell[1], c + len(rep_cols) + 4)[0] if mean_cell else None
            round_recorded = first_number_to_right(ws, round_cell[0], round_cell[1], c + len(rep_cols) + 4)[0] if round_cell else None
            vals = []
            for j, col in enumerate(rep_cols, start=1):
                def get(name):
                    cell = label_cells.get(name)
                    return number(ws.cell(cell[0], col).value) if cell else None
                empty = get("空坩埚")
                empty_sample = get("空坩埚+试样")
                sample_mass_recorded = get("试样")
                cb_ash = get("坩埚+炭黑+灰分")
                ash = get("坩埚+灰分")
                cb_mass_recorded = get("炭黑")
                cb_pct_recorded = get("炭黑含量(%)")
                sample_mass = empty_sample - empty if None not in (empty_sample, empty) else np.nan
                cb_mass = cb_ash - ash if None not in (cb_ash, ash) else np.nan
                cb_pct = cb_mass / sample_mass * 100 if sample_mass and not np.isnan(sample_mass) else np.nan
                vals.append(cb_pct)
                rows.append(
                    {
                        "file_key": "record_7449_7453",
                        "file_name": path.name,
                        "sheet": ws.title,
                        "product_type": "pipe",
                        "sample_id": base_id,
                        "sample_label": label,
                        "surface_type": surface,
                        "thickness_mm": thickness,
                        "replicate": j,
                        "block_row": r,
                        "block_col": c,
                        "source_row": label_cells["空坩埚"][0] if "空坩埚" in label_cells else None,
                        "source_col": col,
                        "crucible_mass_g": empty,
                        "crucible_plus_sample_g": empty_sample,
                        "sample_mass_recorded_g": sample_mass_recorded,
                        "sample_mass_calc_g": sample_mass,
                        "crucible_plus_cb_ash_g": cb_ash,
                        "crucible_plus_ash_g": ash,
                        "carbon_black_mass_recorded_g": cb_mass_recorded,
                        "carbon_black_mass_calc_g": cb_mass,
                        "carbon_black_pct_recorded": cb_pct_recorded,
                        "carbon_black_pct_calc": cb_pct,
                        "carbon_black_value_diff_pct": (
                            cb_pct - cb_pct_recorded
                            if cb_pct_recorded is not None
                            else np.nan
                        ),
                    }
                )
            vals = [x for x in vals if not np.isnan(x)]
            blocks.append(
                {
                    "file_key": "record_7449_7453",
                    "sample_id": base_id,
                    "sample_label": label,
                    "surface_type": surface,
                    "thickness_mm": thickness,
                    "n_replicates": len(vals),
                    "mean_calc_pct": float(np.mean(vals)) if vals else None,
                    "mean_recorded_pct": mean_recorded,
                    "rounded_recorded_1dp": round_recorded,
                }
            )
    wb.close()
    return pd.DataFrame(rows), pd.DataFrame(blocks)


# ---------------------------------------------------------------------------
# density
# ---------------------------------------------------------------------------
def parse_density():
    rows = []
    blocks = []
    path = FILES["record_7449_7453"]
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["密度"]
    for r in range(1, ws.max_row + 1):
        for c in range(1, ws.max_column + 1):
            label = text(ws.cell(r, c).value)
            if not label or not re.search(r"\d", label) and label not in {"GENGE", "song-11", "song-12"}:
                continue
            if text(ws.cell(r + 1, c).value) != "空气":
                continue
            next_block_col = ws.max_column + 1
            for cc in range(c + 1, ws.max_column + 1):
                v2 = text(ws.cell(r, cc).value)
                if v2 and (re.search(r"\d", v2) or v2 in {"GENGE", "song-11", "song-12"}) and text(ws.cell(r + 1, cc).value) == "空气":
                    next_block_col = cc
                    break
            medium_row = r + 2
            medium = text(ws.cell(medium_row, c).value)
            if medium not in {"乙醇", "水"}:
                continue
            rep_cols = [
                cc
                for cc in range(c + 1, next_block_col)
                if number(ws.cell(r + 1, cc).value) is not None
            ]
            if not rep_cols:
                continue
            m_code = re.match(r"(\d+)", label)
            base_id = m_code.group(1) if m_code else label
            is_pe = base_id in {"7449", "7450", "7451", "7452", "7453"}
            for j, col in enumerate(rep_cols, start=1):
                air = number(ws.cell(r + 1, col).value)
                medium_mass = number(ws.cell(medium_row, col).value)
                density = number(ws.cell(r + 3, col).value)
                rho = 0.789 if medium == "乙醇" else 1.0
                dens_calc = air / (air - medium_mass) * rho if None not in (air, medium_mass) and air != medium_mass else np.nan
                rows.append(
                    {
                        "file_key": "record_7449_7453",
                        "file_name": path.name,
                        "sheet": ws.title,
                        "product_type": "pipe" if is_pe else "other",
                        "sample_id": base_id,
                        "sample_label": label,
                        "material_group": "PE" if is_pe else "other/unknown",
                        "medium": medium,
                        "rho_medium_assumed": rho,
                        "replicate": j,
                        "block_row": r,
                        "block_col": c,
                        "source_row": r + 3,
                        "source_col": col,
                        "air_mass_g": air,
                        "medium_mass_g": medium_mass,
                        "density_recorded_g_cm3": density,
                        "density_calc_g_cm3": dens_calc,
                        "density_diff": (
                            dens_calc - density
                            if density is not None and not np.isnan(dens_calc)
                            else np.nan
                        ),
                    }
                )
            # summary
            mean_cell = find_label_cell(ws, r + 3, min(r + 7, ws.max_row), c, c + len(rep_cols) + 2, "平均")
            round_cell = find_label_cell(ws, r + 3, min(r + 7, ws.max_row), c, c + len(rep_cols) + 2, "修约")
            blocks.append(
                {
                    "file_key": "record_7449_7453",
                    "sample_id": base_id,
                    "material_group": "PE" if is_pe else "other/unknown",
                    "medium": medium,
                    "n_replicates": len(rep_cols),
                    "mean_recorded_g_cm3": first_number_to_right(ws, mean_cell[0], mean_cell[1], c + len(rep_cols) + 2)[0] if mean_cell else None,
                    "rounded_recorded_g_cm3": first_number_to_right(ws, round_cell[0], round_cell[1], c + len(rep_cols) + 2)[0] if round_cell else None,
                }
            )
    wb.close()
    return pd.DataFrame(rows), pd.DataFrame(blocks)


# ---------------------------------------------------------------------------
# MFR (fittings)
# ---------------------------------------------------------------------------
def parse_mfr():
    path = FILES["fittings_8610_8615"]
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["MFR"]
    sample_label = text(ws.cell(1, 1).value)
    interval = number(ws.cell(2, 2).value)
    masses = [number(ws.cell(r, 2).value) for r in range(3, 6)]
    mfr_recorded = number(ws.cell(6, 2).value)
    mean_mass = float(np.mean([m for m in masses if m is not None])) if any(m is not None for m in masses) else np.nan
    mfr_calc = mean_mass * 600 / interval if interval else np.nan
    wb.close()
    return pd.DataFrame(
        [
            {
                "file_key": "fittings_8610_8615",
                "file_name": path.name,
                "sheet": "MFR",
                "product_type": "fitting",
                "sample_id": sample_label,
                "interval_s": interval,
                "mass_1_g": masses[0],
                "mass_2_g": masses[1],
                "mass_3_g": masses[2],
                "mean_mass_g": mean_mass,
                "mfr_recorded_g_10min": mfr_recorded,
                "mfr_calc_g_10min": mfr_calc,
                "mfr_diff": mfr_calc - mfr_recorded if mfr_recorded is not None else np.nan,
                "source_row": 6,
                "source_col": 2,
            }
        ]
    )


# ---------------------------------------------------------------------------
# crucible tare
# ---------------------------------------------------------------------------
def parse_crucible_tare():
    path = FILES["crucible_tare"]
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.worksheets[0]
    rows = []
    for col_pair in ((1, 2), (4, 5)):
        for r in range(1, ws.max_row + 1):
            cid = text(ws.cell(r, col_pair[0]).value)
            mass = number(ws.cell(r, col_pair[1]).value)
            if not cid or mass is None or cid == "编号":
                continue
            m = re.search(r"(\d+(?:\.\d+)?)\s*ml", cid, re.I)
            rows.append(
                {
                    "file_key": "crucible_tare",
                    "file_name": path.name,
                    "sheet": ws.title,
                    "crucible_id": cid,
                    "volume_ml": float(m.group(1)) if m else None,
                    "mass_g": mass,
                    "source_row": r,
                    "source_col": col_pair[1],
                }
            )
    wb.close()
    return pd.DataFrame(rows)


def main():
    inventory = sheet_inventory()
    inventory.to_csv(AUDIT / "file_inventory.csv", index=False, encoding="utf-8-sig")
    ash_rep, ash_blocks = parse_ash()
    ash_rep.to_csv(TIDY / "ash_replicates.csv", index=False, encoding="utf-8-sig")
    ash_blocks.to_csv(AUDIT / "ash_blocks.csv", index=False, encoding="utf-8-sig")
    dim_meas, dim_specs = parse_dimensions()
    dim_meas.to_csv(TIDY / "dimension_measurements.csv", index=False, encoding="utf-8-sig")
    dim_specs.to_csv(TIDY / "dimension_specs.csv", index=False, encoding="utf-8-sig")
    rev, rev_blocks = parse_reversion()
    rev.to_csv(TIDY / "reversion_measurements.csv", index=False, encoding="utf-8-sig")
    rev_blocks.to_csv(AUDIT / "reversion_blocks.csv", index=False, encoding="utf-8-sig")
    hyd = parse_hydrostatic()
    hyd.to_csv(TIDY / "hydrostatic_measurements.csv", index=False, encoding="utf-8-sig")
    elong, elong_blocks = parse_elongation()
    elong.to_csv(TIDY / "elongation_measurements.csv", index=False, encoding="utf-8-sig")
    elong_blocks.to_csv(AUDIT / "elongation_blocks.csv", index=False, encoding="utf-8-sig")
    cb, cb_blocks = parse_carbon_black()
    cb.to_csv(TIDY / "carbon_black_measurements.csv", index=False, encoding="utf-8-sig")
    cb_blocks.to_csv(AUDIT / "carbon_black_blocks.csv", index=False, encoding="utf-8-sig")
    dens, dens_blocks = parse_density()
    dens.to_csv(TIDY / "density_measurements.csv", index=False, encoding="utf-8-sig")
    dens_blocks.to_csv(AUDIT / "density_blocks.csv", index=False, encoding="utf-8-sig")
    mfr = parse_mfr()
    mfr.to_csv(TIDY / "mfr_summary.csv", index=False, encoding="utf-8-sig")
    tare = parse_crucible_tare()
    tare.to_csv(TIDY / "crucible_tare.csv", index=False, encoding="utf-8-sig")
    print("inventory rows:", len(inventory))
    print("ash replicates:", len(ash_rep))
    print("ash blocks:", len(ash_blocks))
    print("dimension measurements:", len(dim_meas))
    print("dimension spec rows:", len(dim_specs))
    print("reversion measurements:", len(rev))
    print("reversion blocks:", len(rev_blocks))
    print("hydrostatic rows:", len(hyd))
    print("elongation rows:", len(elong))
    print("carbon black rows:", len(cb))
    print("density rows:", len(dens))
    print("mfr rows:", len(mfr))
    print("crucible tare rows:", len(tare))
    print(
        ash_blocks[
            [
                "file_key",
                "sample_label",
                "variant",
                "round_seq",
                "round_label",
                "n_replicates",
                "mean_calc",
                "mean_recorded",
                "mean_matches",
                "rounded_calc_all_2dp",
                "rounded_calc_from_recorded_mean_2dp",
                "rounded_recorded",
                "flag_recorded_uses_empty_mass_denominator",
            ]
        ].to_string(index=False)
    )


if __name__ == "__main__":
    main()
