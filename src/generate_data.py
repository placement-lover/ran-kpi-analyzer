"""Deterministic synthetic 3GPP-style LTE & 5G NR PM counter generator.

Generates 7 days × 24 hours × 30 cells (10 multi-sector sites × 3 sectors each)
totalling 5,040 hourly performance management (PM) records, with realistic diurnal
traffic curves and 8 explicitly injected ground-truth RF/capacity/mobility faults.
"""

from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

ROOT_CAUSE_WEAK_COVERAGE = "Weak Coverage"
ROOT_CAUSE_INTERFERENCE = "Interference"
ROOT_CAUSE_CAPACITY = "Capacity Exhaustion"
ROOT_CAUSE_MOBILITY = "Mobility Drops"

CSV_COLUMNS = [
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
]


@dataclass(frozen=True)
class FaultSpec:
    """Configuration for a synthetic ground-truth cell fault."""

    cell_id: str
    primary_root_cause: str
    description: str


# 8 labeled ground-truth faults (4 categories × 2 cells, spanning 4G_LTE and 5G_NR)
DEFAULT_FAULTS: tuple[FaultSpec, ...] = (
    FaultSpec(
        cell_id="SITE_02_S1",
        primary_root_cause=ROOT_CAUSE_WEAK_COVERAGE,
        description="RSRP < -105 dBm with elevated RRC setup failures (RRC Setup SR < 97%)",
    ),
    FaultSpec(
        cell_id="SITE_07_S2",
        primary_root_cause=ROOT_CAUSE_WEAK_COVERAGE,
        description="RSRP < -105 dBm with elevated RRC setup failures (RRC Setup SR < 97%)",
    ),
    FaultSpec(
        cell_id="SITE_03_S3",
        primary_root_cause=ROOT_CAUSE_INTERFERENCE,
        description="Strong RSRP > -88 dBm with degraded SINR < -1 dB and RSRQ < -14 dB",
    ),
    FaultSpec(
        cell_id="SITE_08_S1",
        primary_root_cause=ROOT_CAUSE_INTERFERENCE,
        description="Strong RSRP > -88 dBm with degraded SINR < -1 dB and RSRQ < -14 dB",
    ),
    FaultSpec(
        cell_id="SITE_04_S2",
        primary_root_cause=ROOT_CAUSE_CAPACITY,
        description="Peak DL PRB Utilization > 88% with degraded DL throughput",
    ),
    FaultSpec(
        cell_id="SITE_09_S3",
        primary_root_cause=ROOT_CAUSE_CAPACITY,
        description="Peak DL PRB Utilization > 88% with degraded DL throughput",
    ),
    FaultSpec(
        cell_id="SITE_05_S1",
        primary_root_cause=ROOT_CAUSE_MOBILITY,
        description="Elevated Drop Call Rate (DCR > 0.8%) and degraded Handover SR (HOSR < 95%)",
    ),
    FaultSpec(
        cell_id="SITE_10_S2",
        primary_root_cause=ROOT_CAUSE_MOBILITY,
        description="Elevated Drop Call Rate (DCR > 0.8%) and degraded Handover SR (HOSR < 95%)",
    ),
)

# Normalized diurnal traffic profile indexed by hour of day (0..23).
# Captures overnight trough (01:00–05:00), morning ramp/peak (09:00–12:00),
# and evening busy hour (18:00–22:00).
DIURNAL_FACTOR = np.array(
    [
        0.40,  # 00:00
        0.28,  # 01:00
        0.22,  # 02:00
        0.20,  # 03:00
        0.23,  # 04:00
        0.32,  # 05:00
        0.48,  # 06:00
        0.66,  # 07:00
        0.82,  # 08:00
        0.92,  # 09:00
        0.95,  # 10:00
        0.91,  # 11:00
        0.86,  # 12:00
        0.84,  # 13:00
        0.86,  # 14:00
        0.89,  # 15:00
        0.93,  # 16:00
        0.97,  # 17:00
        1.00,  # 18:00
        1.00,  # 19:00
        0.96,  # 20:00
        0.88,  # 21:00
        0.72,  # 22:00
        0.54,  # 23:00
    ],
    dtype=float,
)


def _build_cell_topology(
    num_sites: int = 10, sectors_per_site: int = 3
) -> list[dict[str, Any]]:
    """Build deterministic multi-sector LTE/5G NR cell inventory."""
    cells: list[dict[str, Any]] = []
    for site_idx in range(1, num_sites + 1):
        site_id = f"SITE_{site_idx:02d}"
        # Sites 01–05 are 4G_LTE, Sites 06–10 are 5G_NR
        rat = "4G_LTE" if site_idx <= num_sites // 2 else "5G_NR"
        for sector in range(1, sectors_per_site + 1):
            cell_id = f"{site_id}_S{sector}"
            cells.append(
                {
                    "site_id": site_id,
                    "cell_id": cell_id,
                    "sector": sector,
                    "rat": rat,
                }
            )
    return cells


def _bounded_count(
    rng: np.random.Generator, trials: np.ndarray, prob: np.ndarray
) -> np.ndarray:
    """Sample binomial success/failure counts safely bounded in [0, trials]."""
    clipped_p = np.clip(prob, 0.0, 1.0)
    return rng.binomial(trials, clipped_p).astype(np.int64)


def generate_synthetic_data(
    output_csv: str | Path = "data/synthetic_ran_pm_counters.csv",
    ground_truth_json: str | Path = "data/ground_truth_faults.json",
    *,
    seed: int = 42,
    days: int = 7,
    start_date: str = "2026-12-21 00:00:00",
    num_sites: int = 10,
    sectors_per_site: int = 3,
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Generate synthetic 3GPP PM counters and ground-truth fault labels.

    Parameters
    ----------
    output_csv:
        Destination path for the generated CSV file.
    ground_truth_json:
        Destination path for the ground-truth fault label metadata JSON.
    seed:
        Random seed ensuring fully deterministic output.
    days:
        Number of consecutive days (24 hours each) to simulate.
    start_date:
        ISO timestamp for the first hourly bucket.
    num_sites:
        Number of multi-sector macro sites.
    sectors_per_site:
        Number of sectors per site.

    Returns
    -------
    tuple[pd.DataFrame, dict[str, Any]]
        Generated PM counter DataFrame and ground-truth fault dictionary.
    """
    rng = np.random.default_rng(seed)
    cells = _build_cell_topology(num_sites=num_sites, sectors_per_site=sectors_per_site)
    fault_map = {spec.cell_id: spec for spec in DEFAULT_FAULTS}

    total_hours = days * 24
    timestamps = pd.date_range(start=start_date, periods=total_hours, freq="h")
    hours_of_day = timestamps.hour.to_numpy()
    day_of_week = timestamps.day_of_week.to_numpy()

    # Slight weekend traffic shift (-6% amplitude on Sat/Sun)
    weekend_scale = np.where(day_of_week >= 5, 0.94, 1.0)
    diurnal = DIURNAL_FACTOR[hours_of_day] * weekend_scale

    frames: list[pd.DataFrame] = []
    fault_records: dict[str, dict[str, Any]] = {}

    for cell in cells:
        cell_id = cell["cell_id"]
        site_id = cell["site_id"]
        sector = cell["sector"]
        rat = cell["rat"]
        is_nr = rat == "5G_NR"
        fault_spec = fault_map.get(cell_id)
        fault_type = fault_spec.primary_root_cause if fault_spec else None

        # Baseline per-cell variation so cells look individually realistic
        load_bias = rng.uniform(-4.0, 4.0)
        rsrp_bias = rng.uniform(-3.0, 3.0)
        sinr_bias = rng.uniform(-1.5, 2.5)
        tput_scale = rng.uniform(0.92, 1.08)

        # Hourly traffic attempt volumes modulated by diurnal curve
        base_rrc_peak = 3600 if is_nr else 2400
        traffic_noise = rng.normal(1.0, 0.04, size=total_hours)
        rrc_att = np.maximum(
            200, np.round(base_rrc_peak * diurnal * traffic_noise)
        ).astype(np.int64)
        erab_att = np.maximum(
            180, np.round(rrc_att * rng.uniform(0.93, 0.98, size=total_hours))
        ).astype(np.int64)
        total_rel = np.maximum(
            180, np.round(erab_att * rng.uniform(0.96, 1.00, size=total_hours))
        ).astype(np.int64)
        ho_att = np.maximum(
            80, np.round(rrc_att * rng.uniform(0.42, 0.56, size=total_hours))
        ).astype(np.int64)

        # Default healthy KPI probability targets & RF profiles
        rrc_sr_prob = rng.uniform(0.9945, 0.9985, size=total_hours)
        erab_sr_prob = rng.uniform(0.9955, 0.9988, size=total_hours)
        dcr_prob = rng.uniform(0.0012, 0.0028, size=total_hours)
        hosr_prob = rng.uniform(0.9875, 0.9960, size=total_hours)

        # Healthy RF metrics: RSRP well above -100 dBm, SINR well above 0 dB
        rsrp = -88.5 + rsrp_bias + rng.normal(0.0, 1.4, size=total_hours)
        rsrq = -9.6 - 1.2 * diurnal + rng.normal(0.0, 0.5, size=total_hours)
        sinr = 13.5 + sinr_bias - 2.0 * diurnal + rng.normal(0.0, 0.9, size=total_hours)

        # Healthy PRB utilization (off-peak ~25%, busy-hour ~65–74%, mean ~50–56%)
        dl_prb = 20.0 + (50.0 + load_bias) * diurnal + rng.normal(0.0, 2.5, size=total_hours)
        ul_prb = 10.0 + (26.0 + 0.4 * load_bias) * diurnal + rng.normal(0.0, 1.8, size=total_hours)

        # Healthy throughput inversely related to load and positively to SINR
        base_tput = 290.0 if is_nr else 78.0
        dl_tput = (
            base_tput
            * tput_scale
            * (1.0 - 0.38 * np.clip(dl_prb / 100.0, 0.0, 0.95))
            * np.clip(0.85 + sinr / 60.0, 0.65, 1.25)
            + rng.normal(0.0, 6.0 if is_nr else 2.2, size=total_hours)
        )

        # Inject labeled ground-truth faults with clear, realistic RF signatures
        if fault_type == ROOT_CAUSE_WEAK_COVERAGE:
            # RSRP < -105 dBm, elevated RRC setup failures (RRC Setup SR < 97%)
            rsrp = -109.5 + rng.normal(0.0, 1.5, size=total_hours)
            rsrq = -12.6 + rng.normal(0.0, 0.5, size=total_hours)
            sinr = 2.6 + rng.normal(0.0, 0.7, size=total_hours)
            rrc_sr_prob = rng.uniform(0.946, 0.964, size=total_hours)
            erab_sr_prob = rng.uniform(0.986, 0.993, size=total_hours)
            dcr_prob = rng.uniform(0.0025, 0.0040, size=total_hours)
            hosr_prob = rng.uniform(0.9825, 0.9885, size=total_hours)
            dl_prb = 18.0 + 44.0 * diurnal + rng.normal(0.0, 2.2, size=total_hours)
            dl_tput = (95.0 if is_nr else 24.0) * tput_scale * (1.0 - 0.25 * diurnal) + rng.normal(
                0.0, 3.0 if is_nr else 1.2, size=total_hours
            )

        elif fault_type == ROOT_CAUSE_INTERFERENCE:
            # Strong RSRP > -88 dBm but degraded SINR < -1 dB and RSRQ < -14 dB
            rsrp = -82.5 + rng.normal(0.0, 1.3, size=total_hours)
            sinr = -2.8 - 1.0 * diurnal + rng.normal(0.0, 0.6, size=total_hours)
            rsrq = -16.2 - 0.9 * diurnal + rng.normal(0.0, 0.5, size=total_hours)
            rrc_sr_prob = rng.uniform(0.9920, 0.9958, size=total_hours)
            erab_sr_prob = rng.uniform(0.9935, 0.9970, size=total_hours)
            dcr_prob = rng.uniform(0.0022, 0.0038, size=total_hours)
            hosr_prob = rng.uniform(0.9825, 0.9890, size=total_hours)
            dl_prb = 22.0 + 45.0 * diurnal + rng.normal(0.0, 2.2, size=total_hours)
            dl_tput = (82.0 if is_nr else 21.0) * tput_scale * (1.0 - 0.30 * diurnal) + rng.normal(
                0.0, 2.5 if is_nr else 1.0, size=total_hours
            )

        elif fault_type == ROOT_CAUSE_CAPACITY:
            # DL PRB Utilization > 88% during peak hours (and mean > 85%) with degraded throughput
            peak_mask = diurnal >= 0.80
            dl_prb = 75.5 + 19.5 * diurnal + rng.normal(0.0, 1.4, size=total_hours)
            dl_prb = np.where(peak_mask, np.maximum(dl_prb, 89.5 + rng.uniform(0.0, 4.0, size=total_hours)), dl_prb)
            ul_prb = 34.0 + 38.0 * diurnal + rng.normal(0.0, 2.0, size=total_hours)
            base_cap_tput = 34.0 if is_nr else 9.5
            dl_tput = base_cap_tput * (1.0 - 0.52 * diurnal) + rng.normal(
                0.0, 1.5 if is_nr else 0.5, size=total_hours
            )
            dl_tput = np.maximum(dl_tput, 6.0 if is_nr else 2.2)

        elif fault_type == ROOT_CAUSE_MOBILITY:
            # DCR > 0.8% and HOSR < 95%
            dcr_prob = rng.uniform(0.0110, 0.0165, size=total_hours)
            hosr_prob = rng.uniform(0.905, 0.935, size=total_hours)
            rrc_sr_prob = rng.uniform(0.9925, 0.9965, size=total_hours)
            erab_sr_prob = rng.uniform(0.9935, 0.9972, size=total_hours)
            dl_prb = 20.0 + 46.0 * diurnal + rng.normal(0.0, 2.2, size=total_hours)

        # Sample integer PM counters strictly respecting 3GPP invariants
        rrc_succ = _bounded_count(rng, rrc_att, rrc_sr_prob)
        erab_succ = _bounded_count(rng, erab_att, erab_sr_prob)
        abnormal_rel = _bounded_count(rng, total_rel, dcr_prob)
        ho_succ = _bounded_count(rng, ho_att, hosr_prob)

        dl_prb = np.clip(dl_prb, 5.0, 99.8)
        ul_prb = np.clip(ul_prb, 3.0, 95.0)
        dl_tput = np.maximum(dl_tput, 1.5)

        cell_df = pd.DataFrame(
            {
                "timestamp": timestamps,
                "site_id": site_id,
                "cell_id": cell_id,
                "sector": sector,
                "rat": rat,
                "rrc_conn_estab_att": rrc_att,
                "rrc_conn_estab_succ": rrc_succ,
                "erab_setup_att": erab_att,
                "erab_setup_succ": erab_succ,
                "abnormal_releases": abnormal_rel,
                "total_releases": total_rel,
                "ho_att": ho_att,
                "ho_succ": ho_succ,
                "rsrp_dbm": np.round(rsrp, 2),
                "rsrq_db": np.round(rsrq, 2),
                "sinr_db": np.round(sinr, 2),
                "dl_prb_util_pct": np.round(dl_prb, 2),
                "ul_prb_util_pct": np.round(ul_prb, 2),
                "dl_throughput_mbps": np.round(dl_tput, 2),
            }
        )
        frames.append(cell_df)

        if fault_spec is not None:
            fault_records[cell_id] = {
                "site_id": site_id,
                "sector": sector,
                "rat": rat,
                "primary_root_cause": fault_spec.primary_root_cause,
                "description": fault_spec.description,
            }

    df = (
        pd.concat(frames, ignore_index=True)
        .sort_values(["timestamp", "site_id", "sector"])
        .reset_index(drop=True)
    )
    df = df[CSV_COLUMNS]

    ground_truth: dict[str, Any] = {
        "metadata": {
            "seed": seed,
            "days": days,
            "hours_per_day": 24,
            "num_sites": num_sites,
            "sectors_per_site": sectors_per_site,
            "total_cells": len(cells),
            "total_rows": len(df),
            "faulty_cells": len(fault_records),
            "healthy_cells": len(cells) - len(fault_records),
        },
        "faults": fault_records,
    }

    output_csv_path = Path(output_csv)
    output_csv_path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(output_csv_path, index=False)

    gt_path = Path(ground_truth_json)
    gt_path.parent.mkdir(parents=True, exist_ok=True)
    gt_path.write_text(json.dumps(ground_truth, indent=2), encoding="utf-8")

    return df, ground_truth


if __name__ == "__main__":
    generated_df, gt = generate_synthetic_data()
    print(
        f"Generated {len(generated_df):,} rows across "
        f"{gt['metadata']['total_cells']} cells "
        f"({gt['metadata']['faulty_cells']} labeled faults, "
        f"{gt['metadata']['healthy_cells']} healthy)."
    )
