"""Rule-based RF root-cause classifier and NDO optimization recommender.

Maps SLA-breaching cells to a primary root cause using weighted 3GPP KPI/RF
signatures and attaches concrete Network Design & Optimization (NDO) actions.
"""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd

from src.kpi_engine import SLAThresholds

ROOT_CAUSE_WEAK_COVERAGE = "Weak Coverage"
ROOT_CAUSE_INTERFERENCE = "Interference"
ROOT_CAUSE_CAPACITY = "Capacity Exhaustion"
ROOT_CAUSE_MOBILITY = "Mobility Drops"
ROOT_CAUSE_HEALTHY = "Healthy"

ALL_ROOT_CAUSES: tuple[str, ...] = (
    ROOT_CAUSE_WEAK_COVERAGE,
    ROOT_CAUSE_INTERFERENCE,
    ROOT_CAUSE_CAPACITY,
    ROOT_CAUSE_MOBILITY,
    ROOT_CAUSE_HEALTHY,
)

RECOMMENDED_ACTIONS: dict[str, str] = {
    ROOT_CAUSE_WEAK_COVERAGE: (
        "Optimize electrical tilt (RET) (reduce downtilt by 1-2 deg), audit SSB/RS "
        "Tx power, and verify antenna azimuth/feeder losses."
    ),
    ROOT_CAUSE_INTERFERENCE: (
        "Flag potential PCI collision/mod-3 conflict, audit overshooting neighbor "
        "cells (uptilt/power reduction), and review interference matrix."
    ),
    ROOT_CAUSE_CAPACITY: (
        "Recommend inter-frequency load balancing (IFLB), tune carrier aggregation "
        "(CA) SCell activation thresholds, and evaluate bandwidth expansion."
    ),
    ROOT_CAUSE_MOBILITY: (
        "Tune A3 handover offset (3-5 dB) & Time-to-Trigger (160-320 ms), and "
        "conduct neighbor relation (ANR) audit for missing/blacklisted adjacencies."
    ),
    ROOT_CAUSE_HEALTHY: (
        "No corrective action required; continue routine automated KPI monitoring."
    ),
}


def _finite(value: Any) -> float | None:
    try:
        val = float(value)
    except (TypeError, ValueError):
        return None
    return val if np.isfinite(val) else None


def _build_evidence(row: pd.Series, cause: str) -> str:
    """Format concise human-readable diagnostic evidence for engineers."""
    rsrp = _finite(row.get("rsrp_dbm_mean"))
    rsrq = _finite(row.get("rsrq_db_mean"))
    sinr = _finite(row.get("sinr_db_mean"))
    rrc_sr = _finite(row.get("rrc_setup_sr_pct"))
    dl_prb = _finite(row.get("dl_prb_util_pct_mean"))
    dl_prb_p90 = _finite(row.get("dl_prb_util_pct_p90"))
    dl_tput = _finite(row.get("dl_throughput_mbps_mean"))
    dcr = _finite(row.get("dcr_pct"))
    hosr = _finite(row.get("hosr_pct"))

    parts: list[str] = []
    if cause == ROOT_CAUSE_WEAK_COVERAGE:
        if rsrp is not None:
            parts.append(f"RSRP={rsrp:.1f} dBm")
        if rrc_sr is not None:
            parts.append(f"RRC SR={rrc_sr:.2f}%")
    elif cause == ROOT_CAUSE_INTERFERENCE:
        if rsrp is not None:
            parts.append(f"RSRP={rsrp:.1f} dBm")
        if sinr is not None:
            parts.append(f"SINR={sinr:.1f} dB")
        if rsrq is not None:
            parts.append(f"RSRQ={rsrq:.1f} dB")
    elif cause == ROOT_CAUSE_CAPACITY:
        if dl_prb is not None:
            parts.append(f"DL PRB avg={dl_prb:.1f}%")
        if dl_prb_p90 is not None:
            parts.append(f"P90={dl_prb_p90:.1f}%")
        if dl_tput is not None:
            parts.append(f"DL Tput={dl_tput:.1f} Mbps")
    elif cause == ROOT_CAUSE_MOBILITY:
        if dcr is not None:
            parts.append(f"DCR={dcr:.2f}%")
        if hosr is not None:
            parts.append(f"HOSR={hosr:.2f}%")
    else:
        return "All KPIs within SLA thresholds"

    return ", ".join(parts) if parts else "Threshold breach detected"


def classify_cell_row(
    row: pd.Series, thresholds: SLAThresholds | None = None
) -> tuple[str, str, str, str]:
    """Classify a single cell KPI row into (root_cause, confidence, evidence, action)."""
    cfg = thresholds or SLAThresholds()

    sla_status = str(row.get("sla_status", "")).upper()
    has_breach = bool(
        row.get("breach_accessibility", False)
        or row.get("breach_retainability", False)
        or row.get("breach_mobility", False)
        or row.get("breach_rf_quality", False)
        or row.get("breach_capacity", False)
    )
    if sla_status == "PASS" or (not has_breach and sla_status != "FAIL"):
        return (
            ROOT_CAUSE_HEALTHY,
            "N/A",
            "All KPIs within SLA thresholds",
            RECOMMENDED_ACTIONS[ROOT_CAUSE_HEALTHY],
        )

    rsrp = _finite(row.get("rsrp_dbm_mean"))
    rsrq = _finite(row.get("rsrq_db_mean"))
    sinr = _finite(row.get("sinr_db_mean"))
    rrc_sr = _finite(row.get("rrc_setup_sr_pct"))
    dl_prb = _finite(row.get("dl_prb_util_pct_mean"))
    dl_prb_p90 = _finite(row.get("dl_prb_util_pct_p90"))
    dcr = _finite(row.get("dcr_pct"))
    hosr = _finite(row.get("hosr_pct"))

    scores: dict[str, int] = {
        ROOT_CAUSE_WEAK_COVERAGE: 0,
        ROOT_CAUSE_INTERFERENCE: 0,
        ROOT_CAUSE_CAPACITY: 0,
        ROOT_CAUSE_MOBILITY: 0,
    }

    # Weak Coverage evidence
    if rsrp is not None and rsrp < -105.0:
        scores[ROOT_CAUSE_WEAK_COVERAGE] += 4
    elif rsrp is not None and rsrp < cfg.rsrp_min_dbm:
        scores[ROOT_CAUSE_WEAK_COVERAGE] += 2
    if rrc_sr is not None and rrc_sr < 97.0:
        scores[ROOT_CAUSE_WEAK_COVERAGE] += 3
    elif rrc_sr is not None and rrc_sr < cfg.rrc_setup_sr_min_pct:
        scores[ROOT_CAUSE_WEAK_COVERAGE] += 1
    if bool(row.get("breach_accessibility", False)):
        scores[ROOT_CAUSE_WEAK_COVERAGE] += 1

    # RF Interference evidence
    if rsrp is not None and rsrp > -88.0 and sinr is not None and sinr < -1.0:
        scores[ROOT_CAUSE_INTERFERENCE] += 4
    elif sinr is not None and sinr < cfg.sinr_min_db:
        scores[ROOT_CAUSE_INTERFERENCE] += 2
    if rsrq is not None and rsrq < -14.0:
        scores[ROOT_CAUSE_INTERFERENCE] += 3
    if rsrp is not None and rsrp > -90.0 and sinr is not None and sinr < cfg.sinr_min_db:
        scores[ROOT_CAUSE_INTERFERENCE] += 1

    # Capacity Exhaustion evidence
    if dl_prb_p90 is not None and dl_prb_p90 > 88.0 and dl_prb is not None and dl_prb > cfg.dl_prb_util_max_pct:
        scores[ROOT_CAUSE_CAPACITY] += 5
    elif dl_prb is not None and dl_prb > cfg.dl_prb_util_max_pct:
        scores[ROOT_CAUSE_CAPACITY] += 3
    elif dl_prb_p90 is not None and dl_prb_p90 > 88.0:
        scores[ROOT_CAUSE_CAPACITY] += 2

    # Mobility / Handover Drops evidence
    if dcr is not None and dcr > 0.8 and hosr is not None and hosr < 95.0:
        scores[ROOT_CAUSE_MOBILITY] += 5
    else:
        if dcr is not None and dcr > cfg.dcr_max_pct:
            scores[ROOT_CAUSE_MOBILITY] += 2
        if hosr is not None and hosr < cfg.hosr_min_pct:
            scores[ROOT_CAUSE_MOBILITY] += 2

    # Deterministic tie-breaking order
    priority_order = [
        ROOT_CAUSE_WEAK_COVERAGE,
        ROOT_CAUSE_INTERFERENCE,
        ROOT_CAUSE_CAPACITY,
        ROOT_CAUSE_MOBILITY,
    ]
    best_cause = max(priority_order, key=lambda cause: scores[cause])
    best_score = scores[best_cause]

    if best_score == 0:
        return (
            ROOT_CAUSE_HEALTHY,
            "Low",
            "SLA breach flag set with insufficient numeric KPI data",
            RECOMMENDED_ACTIONS[ROOT_CAUSE_HEALTHY],
        )

    confidence = "High" if best_score >= 5 else "Medium" if best_score >= 2 else "Low"
    evidence = _build_evidence(row, best_cause)
    return best_cause, confidence, evidence, RECOMMENDED_ACTIONS[best_cause]


def classify_cells(
    cell_eval: pd.DataFrame, thresholds: SLAThresholds | None = None
) -> pd.DataFrame:
    """Attach root-cause classification, confidence, evidence, and NDO action to all cells."""
    out = cell_eval.copy()
    if out.empty:
        out["primary_root_cause"] = pd.Series(dtype=str)
        out["root_cause_confidence"] = pd.Series(dtype=str)
        out["diagnostic_evidence"] = pd.Series(dtype=str)
        out["recommended_action"] = pd.Series(dtype=str)
        return out

    results = out.apply(lambda row: classify_cell_row(row, thresholds), axis=1)
    out["primary_root_cause"] = [res[0] for res in results]
    out["root_cause_confidence"] = [res[1] for res in results]
    out["diagnostic_evidence"] = [res[2] for res in results]
    out["recommended_action"] = [res[3] for res in results]
    return out


def evaluate_against_ground_truth(
    classified_df: pd.DataFrame, ground_truth_path: str | Path
) -> dict[str, Any]:
    """Compare classified cell root causes against labeled ground-truth JSON."""
    payload = json.loads(Path(ground_truth_path).read_text(encoding="utf-8"))
    fault_labels: dict[str, dict[str, Any]] = payload.get("faults", {})

    y_true: list[str] = []
    y_pred: list[str] = []
    mismatches: list[dict[str, str]] = []

    for _, row in classified_df.iterrows():
        cell_id = str(row["cell_id"])
        expected = fault_labels.get(cell_id, {}).get("primary_root_cause", ROOT_CAUSE_HEALTHY)
        predicted = str(row["primary_root_cause"])
        y_true.append(expected)
        y_pred.append(predicted)
        if expected != predicted:
            mismatches.append(
                {"cell_id": cell_id, "expected": expected, "predicted": predicted}
            )

    total = len(y_true)
    correct = sum(t == p for t, p in zip(y_true, y_pred))
    fault_classes = [c for c in ALL_ROOT_CAUSES if c != ROOT_CAUSE_HEALTHY]

    per_class: dict[str, dict[str, float | int]] = {}
    for cls in fault_classes:
        tp = sum(t == cls and p == cls for t, p in zip(y_true, y_pred))
        fp = sum(t != cls and p == cls for t, p in zip(y_true, y_pred))
        fn = sum(t == cls and p != cls for t, p in zip(y_true, y_pred))
        precision = tp / (tp + fp) if (tp + fp) > 0 else 1.0
        recall = tp / (tp + fn) if (tp + fn) > 0 else 1.0
        per_class[cls] = {
            "tp": tp,
            "fp": fp,
            "fn": fn,
            "precision": round(precision, 4),
            "recall": round(recall, 4),
        }

    total_faults = sum(t != ROOT_CAUSE_HEALTHY for t in y_true)
    detected_faults = sum(
        t != ROOT_CAUSE_HEALTHY and t == p for t, p in zip(y_true, y_pred)
    )
    false_positives = sum(
        t == ROOT_CAUSE_HEALTHY and p != ROOT_CAUSE_HEALTHY for t, p in zip(y_true, y_pred)
    )
    macro_precision = float(np.mean([v["precision"] for v in per_class.values()]))
    macro_recall = float(np.mean([v["recall"] for v in per_class.values()]))

    return {
        "total_cells": total,
        "correct_cells": correct,
        "accuracy": round(correct / total, 4) if total > 0 else 0.0,
        "total_faults": total_faults,
        "faults_detected": detected_faults,
        "false_positives": false_positives,
        "macro_precision": round(macro_precision, 4),
        "macro_recall": round(macro_recall, 4),
        "per_class": per_class,
        "mismatches": mismatches,
    }
