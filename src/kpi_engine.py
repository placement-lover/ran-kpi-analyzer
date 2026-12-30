"""3GPP RAN KPI calculation engine and SLA threshold evaluator.

Computes row-level, cell-aggregated (weighted ratio-of-sums per 3GPP practice),
and network-hourly KPIs with safe handling of zero-division, NaN/missing values,
and empty input slices.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

REQUIRED_COLUMNS: tuple[str, ...] = (
    "timestamp",
    "site_id",
    "cell_id",
    "sector",
    "rat",
    "rrc_conn_estab_att",
    "rrc_conn_estab_succ",
    "erab_setup_att",
    "erab_setup_succ",
    "abnormal_releases",
    "total_releases",
    "ho_att",
    "ho_succ",
    "rsrp_dbm",
    "rsrq_db",
    "sinr_db",
    "dl_prb_util_pct",
    "ul_prb_util_pct",
    "dl_throughput_mbps",
)

COUNTER_COLUMNS: tuple[str, ...] = (
    "rrc_conn_estab_att",
    "rrc_conn_estab_succ",
    "erab_setup_att",
    "erab_setup_succ",
    "abnormal_releases",
    "total_releases",
    "ho_att",
    "ho_succ",
)

RF_METRIC_COLUMNS: tuple[str, ...] = (
    "rsrp_dbm",
    "rsrq_db",
    "sinr_db",
    "dl_prb_util_pct",
    "dl_throughput_mbps",
)

CELL_KPI_COLUMNS: list[str] = [
    "cell_id",
    "site_id",
    "sector",
    "rat",
    "sample_count",
    *COUNTER_COLUMNS,
    "rrc_setup_sr_pct",
    "erab_setup_sr_pct",
    "cssr_pct",
    "dcr_pct",
    "hosr_pct",
    "rsrp_dbm_mean",
    "rsrp_dbm_p10",
    "rsrp_dbm_p90",
    "rsrq_db_mean",
    "rsrq_db_p10",
    "rsrq_db_p90",
    "sinr_db_mean",
    "sinr_db_p10",
    "sinr_db_p90",
    "dl_prb_util_pct_mean",
    "dl_prb_util_pct_p10",
    "dl_prb_util_pct_p90",
    "ul_prb_util_pct_mean",
    "dl_throughput_mbps_mean",
    "dl_throughput_mbps_p10",
    "dl_throughput_mbps_p90",
]

HOURLY_TREND_COLUMNS: list[str] = [
    "timestamp",
    "cell_count",
    "rrc_setup_sr_pct",
    "erab_setup_sr_pct",
    "cssr_pct",
    "dcr_pct",
    "hosr_pct",
    "rsrp_dbm",
    "rsrq_db",
    "sinr_db",
    "dl_prb_util_pct",
    "ul_prb_util_pct",
    "dl_throughput_mbps",
]


@dataclass(frozen=True)
class SLAThresholds:
    """Configurable 3GPP RAN SLA threshold policy."""

    rrc_setup_sr_min_pct: float = 99.0
    cssr_min_pct: float = 98.5
    dcr_max_pct: float = 0.5
    hosr_min_pct: float = 98.0
    rsrp_min_dbm: float = -100.0
    sinr_min_db: float = 0.0
    dl_prb_util_max_pct: float = 85.0


def _safe_ratio(
    numerator: pd.Series | np.ndarray, denominator: pd.Series | np.ndarray
) -> np.ndarray:
    """Compute element-wise numerator / denominator returning NaN on invalid divisors."""
    num = np.asarray(numerator, dtype=float)
    den = np.asarray(denominator, dtype=float)
    out = np.full(np.broadcast_shapes(num.shape, den.shape), np.nan, dtype=float)
    valid = np.isfinite(num) & np.isfinite(den) & (den > 0.0)
    np.divide(num, den, out=out, where=valid)
    return out


def _safe_percentile(values: pd.Series, q: float) -> float:
    """Compute percentile ignoring NaN values; returns NaN if no valid values exist."""
    arr = pd.to_numeric(values, errors="coerce").to_numpy(dtype=float)
    arr = arr[np.isfinite(arr)]
    if arr.size == 0:
        return float("nan")
    return float(np.percentile(arr, q))


def _safe_sum(values: pd.Series) -> float:
    """Sum numeric values while keeping all-NaN slices as NaN instead of 0."""
    return float(pd.to_numeric(values, errors="coerce").sum(min_count=1))


def _validate_columns(df: pd.DataFrame) -> None:
    missing = [col for col in REQUIRED_COLUMNS if col not in df.columns]
    if missing:
        raise ValueError(f"Input PM DataFrame missing required columns: {missing}")


def load_pm_data(csv_path: str | Path) -> pd.DataFrame:
    """Load and validate a 3GPP PM counter CSV file."""
    df = pd.read_csv(csv_path)
    _validate_columns(df)
    df["timestamp"] = pd.to_datetime(df["timestamp"])
    for col in (*COUNTER_COLUMNS, *RF_METRIC_COLUMNS, "ul_prb_util_pct"):
        df[col] = pd.to_numeric(df[col], errors="coerce")
    return df


def compute_row_kpis(df: pd.DataFrame) -> pd.DataFrame:
    """Attach per-row 3GPP KPI percentage columns to PM counter data safely."""
    _validate_columns(df)
    out = df.copy()
    if out.empty:
        for col in (
            "rrc_setup_sr_pct",
            "erab_setup_sr_pct",
            "cssr_pct",
            "dcr_pct",
            "hosr_pct",
        ):
            out[col] = pd.Series(dtype=float)
        return out

    rrc_ratio = _safe_ratio(out["rrc_conn_estab_succ"], out["rrc_conn_estab_att"])
    erab_ratio = _safe_ratio(out["erab_setup_succ"], out["erab_setup_att"])
    dcr_ratio = _safe_ratio(out["abnormal_releases"], out["total_releases"])
    hosr_ratio = _safe_ratio(out["ho_succ"], out["ho_att"])

    out["rrc_setup_sr_pct"] = rrc_ratio * 100.0
    out["erab_setup_sr_pct"] = erab_ratio * 100.0
    out["cssr_pct"] = (rrc_ratio * erab_ratio) * 100.0
    out["dcr_pct"] = dcr_ratio * 100.0
    out["hosr_pct"] = hosr_ratio * 100.0
    return out


def aggregate_cell_kpis(df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate PM counters per cell using weighted 3GPP ratio-of-sums KPI formulas."""
    _validate_columns(df)
    if df.empty:
        return pd.DataFrame(columns=CELL_KPI_COLUMNS)

    records: list[dict[str, Any]] = []
    for cell_id, grp in df.groupby("cell_id", sort=True):
        row: dict[str, Any] = {
            "cell_id": cell_id,
            "site_id": grp["site_id"].iloc[0],
            "sector": grp["sector"].iloc[0],
            "rat": grp["rat"].iloc[0],
            "sample_count": int(len(grp)),
        }

        sums = {col: _safe_sum(grp[col]) for col in COUNTER_COLUMNS}
        row.update(sums)

        rrc_ratio = _safe_ratio(
            np.array([sums["rrc_conn_estab_succ"]]),
            np.array([sums["rrc_conn_estab_att"]]),
        )[0]
        erab_ratio = _safe_ratio(
            np.array([sums["erab_setup_succ"]]),
            np.array([sums["erab_setup_att"]]),
        )[0]
        dcr_ratio = _safe_ratio(
            np.array([sums["abnormal_releases"]]),
            np.array([sums["total_releases"]]),
        )[0]
        hosr_ratio = _safe_ratio(
            np.array([sums["ho_succ"]]),
            np.array([sums["ho_att"]]),
        )[0]

        row["rrc_setup_sr_pct"] = float(rrc_ratio * 100.0) if np.isfinite(rrc_ratio) else float("nan")
        row["erab_setup_sr_pct"] = float(erab_ratio * 100.0) if np.isfinite(erab_ratio) else float("nan")
        row["cssr_pct"] = (
            float((rrc_ratio * erab_ratio) * 100.0)
            if np.isfinite(rrc_ratio) and np.isfinite(erab_ratio)
            else float("nan")
        )
        row["dcr_pct"] = float(dcr_ratio * 100.0) if np.isfinite(dcr_ratio) else float("nan")
        row["hosr_pct"] = float(hosr_ratio * 100.0) if np.isfinite(hosr_ratio) else float("nan")

        for metric in RF_METRIC_COLUMNS:
            numeric = pd.to_numeric(grp[metric], errors="coerce")
            row[f"{metric}_mean"] = float(numeric.mean()) if numeric.notna().any() else float("nan")
            row[f"{metric}_p10"] = _safe_percentile(numeric, 10)
            row[f"{metric}_p90"] = _safe_percentile(numeric, 90)

        ul_prb = pd.to_numeric(grp["ul_prb_util_pct"], errors="coerce")
        row["ul_prb_util_pct_mean"] = float(ul_prb.mean()) if ul_prb.notna().any() else float("nan")
        records.append(row)

    return pd.DataFrame(records, columns=CELL_KPI_COLUMNS)


def _compute_severity_score(row: pd.Series, thresholds: SLAThresholds) -> float:
    """Compute weighted degradation score (higher = worse) for cell ranking."""
    score = 0.0

    rrc_sr = row.get("rrc_setup_sr_pct", np.nan)
    if np.isfinite(rrc_sr) and rrc_sr < thresholds.rrc_setup_sr_min_pct:
        score += (thresholds.rrc_setup_sr_min_pct - rrc_sr) * 10.0

    cssr = row.get("cssr_pct", np.nan)
    if np.isfinite(cssr) and cssr < thresholds.cssr_min_pct:
        score += (thresholds.cssr_min_pct - cssr) * 8.0

    dcr = row.get("dcr_pct", np.nan)
    if np.isfinite(dcr) and dcr > thresholds.dcr_max_pct:
        score += (dcr - thresholds.dcr_max_pct) * 30.0

    hosr = row.get("hosr_pct", np.nan)
    if np.isfinite(hosr) and hosr < thresholds.hosr_min_pct:
        score += (thresholds.hosr_min_pct - hosr) * 6.0

    rsrp = row.get("rsrp_dbm_mean", np.nan)
    if np.isfinite(rsrp) and rsrp < thresholds.rsrp_min_dbm:
        score += (thresholds.rsrp_min_dbm - rsrp) * 3.0

    sinr = row.get("sinr_db_mean", np.nan)
    if np.isfinite(sinr) and sinr < thresholds.sinr_min_db:
        score += (thresholds.sinr_min_db - sinr) * 7.0

    dl_prb = row.get("dl_prb_util_pct_mean", np.nan)
    if np.isfinite(dl_prb) and dl_prb > thresholds.dl_prb_util_max_pct:
        score += (dl_prb - thresholds.dl_prb_util_max_pct) * 8.0

    return round(float(score), 2)


def evaluate_sla_compliance(
    cell_kpis: pd.DataFrame, thresholds: SLAThresholds | None = None
) -> pd.DataFrame:
    """Evaluate configurable SLA breach flags and status for each aggregated cell."""
    cfg = thresholds or SLAThresholds()
    out = cell_kpis.copy()

    breach_cols = [
        "breach_accessibility",
        "breach_retainability",
        "breach_mobility",
        "breach_rf_quality",
        "breach_capacity",
    ]
    if out.empty:
        for col in breach_cols:
            out[col] = pd.Series(dtype=bool)
        out["sla_breach_count"] = pd.Series(dtype=int)
        out["sla_breached_domains"] = pd.Series(dtype=str)
        out["sla_status"] = pd.Series(dtype=str)
        out["severity_score"] = pd.Series(dtype=float)
        return out

    rrc_breach = out["rrc_setup_sr_pct"].lt(cfg.rrc_setup_sr_min_pct).fillna(False)
    cssr_breach = out["cssr_pct"].lt(cfg.cssr_min_pct).fillna(False)
    out["breach_accessibility"] = (rrc_breach | cssr_breach).astype(bool)

    out["breach_retainability"] = out["dcr_pct"].gt(cfg.dcr_max_pct).fillna(False).astype(bool)
    out["breach_mobility"] = out["hosr_pct"].lt(cfg.hosr_min_pct).fillna(False).astype(bool)

    rsrp_breach = out["rsrp_dbm_mean"].lt(cfg.rsrp_min_dbm).fillna(False)
    sinr_breach = out["sinr_db_mean"].lt(cfg.sinr_min_db).fillna(False)
    out["breach_rf_quality"] = (rsrp_breach | sinr_breach).astype(bool)

    out["breach_capacity"] = (
        out["dl_prb_util_pct_mean"].gt(cfg.dl_prb_util_max_pct).fillna(False).astype(bool)
    )

    domain_map = [
        ("breach_accessibility", "Accessibility"),
        ("breach_retainability", "Retainability"),
        ("breach_mobility", "Mobility"),
        ("breach_rf_quality", "RF Quality"),
        ("breach_capacity", "Capacity"),
    ]

    breached_domains: list[str] = []
    for _, row in out.iterrows():
        labels = [label for col, label in domain_map if bool(row[col])]
        breached_domains.append(", ".join(labels) if labels else "None")

    out["sla_breach_count"] = out[breach_cols].sum(axis=1).astype(int)
    out["sla_breached_domains"] = breached_domains
    out["sla_status"] = np.where(out["sla_breach_count"] == 0, "PASS", "FAIL")
    out["severity_score"] = out.apply(lambda r: _compute_severity_score(r, cfg), axis=1)
    return out


def compute_hourly_trends(df: pd.DataFrame) -> pd.DataFrame:
    """Compute hourly network-wide KPI trend table using weighted ratio-of-sums."""
    _validate_columns(df)
    if df.empty:
        return pd.DataFrame(columns=HOURLY_TREND_COLUMNS)

    records: list[dict[str, Any]] = []
    for ts, grp in df.groupby("timestamp", sort=True):
        sums = {col: _safe_sum(grp[col]) for col in COUNTER_COLUMNS}
        rrc_ratio = _safe_ratio(
            np.array([sums["rrc_conn_estab_succ"]]),
            np.array([sums["rrc_conn_estab_att"]]),
        )[0]
        erab_ratio = _safe_ratio(
            np.array([sums["erab_setup_succ"]]),
            np.array([sums["erab_setup_att"]]),
        )[0]
        dcr_ratio = _safe_ratio(
            np.array([sums["abnormal_releases"]]),
            np.array([sums["total_releases"]]),
        )[0]
        hosr_ratio = _safe_ratio(
            np.array([sums["ho_succ"]]),
            np.array([sums["ho_att"]]),
        )[0]

        records.append(
            {
                "timestamp": ts,
                "cell_count": int(grp["cell_id"].nunique()),
                "rrc_setup_sr_pct": float(rrc_ratio * 100.0) if np.isfinite(rrc_ratio) else float("nan"),
                "erab_setup_sr_pct": float(erab_ratio * 100.0) if np.isfinite(erab_ratio) else float("nan"),
                "cssr_pct": (
                    float((rrc_ratio * erab_ratio) * 100.0)
                    if np.isfinite(rrc_ratio) and np.isfinite(erab_ratio)
                    else float("nan")
                ),
                "dcr_pct": float(dcr_ratio * 100.0) if np.isfinite(dcr_ratio) else float("nan"),
                "hosr_pct": float(hosr_ratio * 100.0) if np.isfinite(hosr_ratio) else float("nan"),
                "rsrp_dbm": float(pd.to_numeric(grp["rsrp_dbm"], errors="coerce").mean()),
                "rsrq_db": float(pd.to_numeric(grp["rsrq_db"], errors="coerce").mean()),
                "sinr_db": float(pd.to_numeric(grp["sinr_db"], errors="coerce").mean()),
                "dl_prb_util_pct": float(pd.to_numeric(grp["dl_prb_util_pct"], errors="coerce").mean()),
                "ul_prb_util_pct": float(pd.to_numeric(grp["ul_prb_util_pct"], errors="coerce").mean()),
                "dl_throughput_mbps": float(pd.to_numeric(grp["dl_throughput_mbps"], errors="coerce").mean()),
            }
        )

    return pd.DataFrame(records, columns=HOURLY_TREND_COLUMNS)


def compute_network_summary(
    cell_eval: pd.DataFrame, raw_df: pd.DataFrame | None = None
) -> dict[str, Any]:
    """Compute executive network-wide KPI averages and SLA compliance counts."""
    total_cells = int(len(cell_eval))
    if total_cells == 0:
        return {
            "total_rows": 0 if raw_df is None else int(len(raw_df)),
            "total_cells": 0,
            "healthy_cells": 0,
            "breaching_cells": 0,
            "sla_pass_rate_pct": 0.0,
            "rrc_setup_sr_pct": float("nan"),
            "cssr_pct": float("nan"),
            "dcr_pct": float("nan"),
            "hosr_pct": float("nan"),
            "rsrp_dbm_mean": float("nan"),
            "sinr_db_mean": float("nan"),
            "dl_prb_util_pct_mean": float("nan"),
            "dl_throughput_mbps_mean": float("nan"),
            "domain_breach_counts": {},
        }

    healthy_cells = int((cell_eval["sla_status"] == "PASS").sum())
    breaching_cells = total_cells - healthy_cells

    summary: dict[str, Any] = {
        "total_rows": int(len(raw_df)) if raw_df is not None else int(cell_eval["sample_count"].sum()),
        "total_cells": total_cells,
        "healthy_cells": healthy_cells,
        "breaching_cells": breaching_cells,
        "sla_pass_rate_pct": round((healthy_cells / total_cells) * 100.0, 2),
        "rrc_setup_sr_pct": float(cell_eval["rrc_setup_sr_pct"].mean()),
        "cssr_pct": float(cell_eval["cssr_pct"].mean()),
        "dcr_pct": float(cell_eval["dcr_pct"].mean()),
        "hosr_pct": float(cell_eval["hosr_pct"].mean()),
        "rsrp_dbm_mean": float(cell_eval["rsrp_dbm_mean"].mean()),
        "sinr_db_mean": float(cell_eval["sinr_db_mean"].mean()),
        "dl_prb_util_pct_mean": float(cell_eval["dl_prb_util_pct_mean"].mean()),
        "dl_throughput_mbps_mean": float(cell_eval["dl_throughput_mbps_mean"].mean()),
        "domain_breach_counts": {
            "Accessibility": int(cell_eval["breach_accessibility"].sum()),
            "Retainability": int(cell_eval["breach_retainability"].sum()),
            "Mobility": int(cell_eval["breach_mobility"].sum()),
            "RF Quality": int(cell_eval["breach_rf_quality"].sum()),
            "Capacity": int(cell_eval["breach_capacity"].sum()),
        },
    }
    return summary
