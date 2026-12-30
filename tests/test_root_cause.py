"""Unit and ground-truth accuracy tests for the RF root-cause classifier."""

from __future__ import annotations

import sys
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.generate_data import generate_synthetic_data
from src.kpi_engine import (
    aggregate_cell_kpis,
    evaluate_sla_compliance,
)
from src.root_cause import (
    ROOT_CAUSE_CAPACITY,
    ROOT_CAUSE_HEALTHY,
    ROOT_CAUSE_INTERFERENCE,
    ROOT_CAUSE_MOBILITY,
    ROOT_CAUSE_WEAK_COVERAGE,
    classify_cell_row,
    classify_cells,
    evaluate_against_ground_truth,
)


def _cell_row(**overrides: object) -> pd.Series:
    base: dict[str, object] = {
        "cell_id": "TEST_C1",
        "site_id": "SITE_01",
        "sector": 1,
        "rat": "4G_LTE",
        "rrc_setup_sr_pct": 99.6,
        "erab_setup_sr_pct": 99.7,
        "cssr_pct": 99.3,
        "dcr_pct": 0.2,
        "hosr_pct": 99.1,
        "rsrp_dbm_mean": -88.0,
        "rsrq_db_mean": -10.0,
        "sinr_db_mean": 13.0,
        "dl_prb_util_pct_mean": 55.0,
        "dl_prb_util_pct_p90": 72.0,
        "dl_throughput_mbps_mean": 58.0,
        "breach_accessibility": False,
        "breach_retainability": False,
        "breach_mobility": False,
        "breach_rf_quality": False,
        "breach_capacity": False,
        "sla_status": "PASS",
    }
    base.update(overrides)
    return pd.Series(base)


def test_healthy_cell_classification() -> None:
    cause, conf, _, action = classify_cell_row(_cell_row())
    assert cause == ROOT_CAUSE_HEALTHY
    assert conf == "N/A"
    assert "monitoring" in action.lower()


def test_weak_coverage_classification_and_action() -> None:
    row = _cell_row(
        rsrp_dbm_mean=-108.8,
        rrc_setup_sr_pct=95.5,
        cssr_pct=94.8,
        sinr_db_mean=2.5,
        breach_accessibility=True,
        breach_rf_quality=True,
        sla_status="FAIL",
    )
    cause, conf, evidence, action = classify_cell_row(row)
    assert cause == ROOT_CAUSE_WEAK_COVERAGE
    assert conf == "High"
    assert "RSRP=" in evidence
    assert "RET" in action or "electrical tilt" in action.lower()
    assert "power" in action.lower()


def test_interference_classification_and_action() -> None:
    row = _cell_row(
        rsrp_dbm_mean=-82.0,
        sinr_db_mean=-3.5,
        rsrq_db_mean=-16.8,
        breach_rf_quality=True,
        sla_status="FAIL",
    )
    cause, conf, evidence, action = classify_cell_row(row)
    assert cause == ROOT_CAUSE_INTERFERENCE
    assert conf == "High"
    assert "SINR=" in evidence
    assert "PCI" in action
    assert "overshooting" in action.lower()


def test_capacity_exhaustion_classification_and_action() -> None:
    row = _cell_row(
        dl_prb_util_pct_mean=88.5,
        dl_prb_util_pct_p90=94.2,
        dl_throughput_mbps_mean=6.5,
        breach_capacity=True,
        sla_status="FAIL",
    )
    cause, conf, evidence, action = classify_cell_row(row)
    assert cause == ROOT_CAUSE_CAPACITY
    assert conf == "High"
    assert "DL PRB" in evidence
    assert "load balancing" in action.lower()
    assert "carrier aggregation" in action.lower()


def test_mobility_drops_classification_and_action() -> None:
    row = _cell_row(
        dcr_pct=1.35,
        hosr_pct=91.8,
        breach_retainability=True,
        breach_mobility=True,
        sla_status="FAIL",
    )
    cause, conf, evidence, action = classify_cell_row(row)
    assert cause == ROOT_CAUSE_MOBILITY
    assert conf == "High"
    assert "DCR=" in evidence and "HOSR=" in evidence
    assert "A3" in action
    assert "3-5 dB" in action
    assert "160-320 ms" in action
    assert "ANR" in action


def test_breaching_cell_with_all_nan_metrics_no_crash() -> None:
    row = _cell_row(
        rsrp_dbm_mean=np.nan,
        rsrq_db_mean=np.nan,
        sinr_db_mean=np.nan,
        rrc_setup_sr_pct=np.nan,
        dl_prb_util_pct_mean=np.nan,
        dl_prb_util_pct_p90=np.nan,
        dcr_pct=np.nan,
        hosr_pct=np.nan,
        breach_rf_quality=True,
        sla_status="FAIL",
    )
    cause, conf, _, _ = classify_cell_row(row)
    assert cause == ROOT_CAUSE_HEALTHY
    assert conf == "Low"


def test_classify_cells_empty_dataframe() -> None:
    res = classify_cells(pd.DataFrame())
    assert res.empty
    for col in (
        "primary_root_cause",
        "root_cause_confidence",
        "diagnostic_evidence",
        "recommended_action",
    ):
        assert col in res.columns


def test_precision_recall_100pct_against_ground_truth(tmp_path: Path) -> None:
    csv_path = tmp_path / "pm.csv"
    gt_path = tmp_path / "gt.json"
    df, gt = generate_synthetic_data(output_csv=csv_path, ground_truth_json=gt_path, seed=42)

    classified = classify_cells(evaluate_sla_compliance(aggregate_cell_kpis(df)))
    metrics = evaluate_against_ground_truth(classified, gt_path)

    assert metrics["total_cells"] == 30
    assert metrics["total_faults"] == 8
    assert metrics["faults_detected"] == 8
    assert metrics["false_positives"] == 0
    assert metrics["accuracy"] == pytest.approx(1.0)
    assert metrics["macro_precision"] == pytest.approx(1.0)
    assert metrics["macro_recall"] == pytest.approx(1.0)
    assert metrics["mismatches"] == []

    for cls_name, cls_stats in metrics["per_class"].items():
        assert cls_stats["precision"] == pytest.approx(1.0), f"{cls_name} precision < 1"
        assert cls_stats["recall"] == pytest.approx(1.0), f"{cls_name} recall < 1"
        assert cls_stats["tp"] == 2
    assert gt["metadata"]["healthy_cells"] == 22


def test_ground_truth_fault_rf_signatures_meet_spec(tmp_path: Path) -> None:
    csv_path = tmp_path / "pm.csv"
    gt_path = tmp_path / "gt.json"
    df, gt = generate_synthetic_data(output_csv=csv_path, ground_truth_json=gt_path, seed=42)
    ev = evaluate_sla_compliance(aggregate_cell_kpis(df)).set_index("cell_id")
    faults = gt["faults"]

    df_ts = df.copy()
    df_ts["hour"] = pd.to_datetime(df_ts["timestamp"]).dt.hour

    for cell_id, meta in faults.items():
        cause = meta["primary_root_cause"]
        row = ev.loc[cell_id]
        if cause == ROOT_CAUSE_WEAK_COVERAGE:
            assert row["rsrp_dbm_mean"] < -105.0
            assert row["rrc_setup_sr_pct"] < 97.0
        elif cause == ROOT_CAUSE_INTERFERENCE:
            assert row["rsrp_dbm_mean"] > -88.0
            assert row["sinr_db_mean"] < -1.0
            assert row["rsrq_db_mean"] < -14.0
        elif cause == ROOT_CAUSE_CAPACITY:
            peak_rows = df_ts[(df_ts["cell_id"] == cell_id) & (df_ts["hour"].isin([18, 19, 20]))]
            assert peak_rows["dl_prb_util_pct"].mean() > 88.0
            assert row["dl_prb_util_pct_mean"] > 85.0
        elif cause == ROOT_CAUSE_MOBILITY:
            assert row["dcr_pct"] > 0.8
            assert row["hosr_pct"] < 95.0

    healthy_ids = [cid for cid in ev.index if cid not in faults]
    assert len(healthy_ids) == 22
    assert (ev.loc[healthy_ids, "sla_status"] == "PASS").all()
