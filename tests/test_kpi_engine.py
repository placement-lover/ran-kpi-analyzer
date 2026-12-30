"""Unit tests for 3GPP KPI calculations, edge cases, and SLA evaluation."""

from __future__ import annotations

import sys
import warnings
from pathlib import Path

import numpy as np
import pandas as pd
import pytest

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.kpi_engine import (
    REQUIRED_COLUMNS,
    SLAThresholds,
    aggregate_cell_kpis,
    compute_hourly_trends,
    compute_network_summary,
    compute_row_kpis,
    evaluate_sla_compliance,
    load_pm_data,
)


def _make_pm_df(rows: list[dict[str, object]]) -> pd.DataFrame:
    df = pd.DataFrame(rows)
    df["timestamp"] = pd.to_datetime(df["timestamp"])
    return df


def _sample_row(**overrides: object) -> dict[str, object]:
    base: dict[str, object] = {
        "timestamp": "2026-12-21 00:00:00",
        "site_id": "SITE_01",
        "cell_id": "SITE_01_S1",
        "sector": 1,
        "rat": "4G_LTE",
        "rrc_conn_estab_att": 1000,
        "rrc_conn_estab_succ": 995,
        "erab_setup_att": 1000,
        "erab_setup_succ": 990,
        "abnormal_releases": 4,
        "total_releases": 1000,
        "ho_att": 500,
        "ho_succ": 495,
        "rsrp_dbm": -90.0,
        "rsrq_db": -10.0,
        "sinr_db": 12.0,
        "dl_prb_util_pct": 55.0,
        "ul_prb_util_pct": 25.0,
        "dl_throughput_mbps": 60.0,
    }
    base.update(overrides)
    return base


def test_exact_rrc_setup_sr_formula() -> None:
    df = _make_pm_df([_sample_row(rrc_conn_estab_att=1250, rrc_conn_estab_succ=1225)])
    res = compute_row_kpis(df)
    assert res["rrc_setup_sr_pct"].iloc[0] == pytest.approx(98.0, abs=1e-9)


def test_exact_cssr_formula() -> None:
    df = _make_pm_df(
        [
            _sample_row(
                rrc_conn_estab_att=1000,
                rrc_conn_estab_succ=980,
                erab_setup_att=500,
                erab_setup_succ=495,
            )
        ]
    )
    res = compute_row_kpis(df)
    expected = (980 / 1000) * (495 / 500) * 100.0
    assert res["cssr_pct"].iloc[0] == pytest.approx(expected, abs=1e-9)


def test_exact_dcr_formula() -> None:
    df = _make_pm_df([_sample_row(abnormal_releases=15, total_releases=2000)])
    res = compute_row_kpis(df)
    assert res["dcr_pct"].iloc[0] == pytest.approx(0.75, abs=1e-9)


def test_exact_hosr_formula() -> None:
    df = _make_pm_df([_sample_row(ho_att=400, ho_succ=382)])
    res = compute_row_kpis(df)
    assert res["hosr_pct"].iloc[0] == pytest.approx(95.5, abs=1e-9)


def test_cell_aggregation_uses_ratio_of_sums() -> None:
    # Hour 1: 90/100 (90%), Hour 2: 900/900 (100%) -> weighted = 990/1000 = 99.0% (NOT 95.0%)
    df = _make_pm_df(
        [
            _sample_row(
                timestamp="2026-12-21 00:00:00",
                rrc_conn_estab_att=100,
                rrc_conn_estab_succ=90,
            ),
            _sample_row(
                timestamp="2026-12-21 01:00:00",
                rrc_conn_estab_att=900,
                rrc_conn_estab_succ=900,
            ),
        ]
    )
    agg = aggregate_cell_kpis(df)
    assert len(agg) == 1
    assert agg["rrc_setup_sr_pct"].iloc[0] == pytest.approx(99.0, abs=1e-9)


def test_rf_percentiles_mean_p10_p90() -> None:
    values = np.linspace(-100.0, -80.0, 11)
    rows = [
        _sample_row(
            timestamp=f"2026-12-21 {h:02d}:00:00",
            rsrp_dbm=float(v),
            sinr_db=float(h),
            dl_prb_util_pct=float(30 + h * 5),
            dl_throughput_mbps=float(50 + h * 2),
        )
        for h, v in enumerate(values)
    ]
    agg = aggregate_cell_kpis(_make_pm_df(rows))
    assert agg["rsrp_dbm_mean"].iloc[0] == pytest.approx(float(np.mean(values)), abs=1e-9)
    assert agg["rsrp_dbm_p10"].iloc[0] == pytest.approx(float(np.percentile(values, 10)), abs=1e-9)
    assert agg["rsrp_dbm_p90"].iloc[0] == pytest.approx(float(np.percentile(values, 90)), abs=1e-9)
    assert agg["sinr_db_p90"].iloc[0] == pytest.approx(float(np.percentile(range(11), 90)), abs=1e-9)


def test_zero_attempts_no_crash_or_warning() -> None:
    df = _make_pm_df(
        [
            _sample_row(
                rrc_conn_estab_att=0,
                rrc_conn_estab_succ=0,
                erab_setup_att=0,
                erab_setup_succ=0,
                ho_att=0,
                ho_succ=0,
            )
        ]
    )
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("error")
        row_res = compute_row_kpis(df)
        agg_res = aggregate_cell_kpis(df)
    assert len(caught) == 0
    assert np.isnan(row_res["rrc_setup_sr_pct"].iloc[0])
    assert np.isnan(row_res["cssr_pct"].iloc[0])
    assert np.isnan(row_res["hosr_pct"].iloc[0])
    assert np.isnan(agg_res["rrc_setup_sr_pct"].iloc[0])
    assert np.isnan(agg_res["cssr_pct"].iloc[0])
    assert np.isnan(agg_res["hosr_pct"].iloc[0])


def test_zero_releases_returns_nan_dcr() -> None:
    df = _make_pm_df([_sample_row(abnormal_releases=0, total_releases=0)])
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("error")
        row_res = compute_row_kpis(df)
        agg_res = aggregate_cell_kpis(df)
    assert len(caught) == 0
    assert np.isnan(row_res["dcr_pct"].iloc[0])
    assert np.isnan(agg_res["dcr_pct"].iloc[0])


def test_nan_and_missing_values_handled_gracefully() -> None:
    df = _make_pm_df(
        [
            _sample_row(
                rrc_conn_estab_att=np.nan,
                rrc_conn_estab_succ=np.nan,
                abnormal_releases=np.nan,
                rsrp_dbm=np.nan,
                sinr_db=np.nan,
            )
        ]
    )
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("error")
        row_res = compute_row_kpis(df)
        agg_res = aggregate_cell_kpis(df)
        eval_res = evaluate_sla_compliance(agg_res)
    assert len(caught) == 0
    assert np.isnan(row_res["cssr_pct"].iloc[0])
    assert np.isnan(agg_res["rsrp_dbm_mean"].iloc[0])
    assert eval_res["sla_status"].iloc[0] == "PASS"


def test_empty_dataframe_slices() -> None:
    empty = pd.DataFrame(columns=list(REQUIRED_COLUMNS))
    row_res = compute_row_kpis(empty)
    agg_res = aggregate_cell_kpis(empty)
    eval_res = evaluate_sla_compliance(agg_res)
    trend_res = compute_hourly_trends(empty)
    summary = compute_network_summary(eval_res, raw_df=empty)

    assert row_res.empty and "cssr_pct" in row_res.columns
    assert agg_res.empty and "rrc_setup_sr_pct" in agg_res.columns
    assert eval_res.empty and "sla_status" in eval_res.columns
    assert trend_res.empty and "dl_prb_util_pct" in trend_res.columns
    assert summary["total_cells"] == 0
    assert summary["total_rows"] == 0


def test_load_pm_data_rejects_missing_columns(tmp_path: Path) -> None:
    bad_csv = tmp_path / "bad.csv"
    bad_csv.write_text("timestamp,site_id,cell_id\n2026-12-21 00:00:00,SITE_01,SITE_01_S1\n", encoding="utf-8")
    with pytest.raises(ValueError, match="missing required columns"):
        load_pm_data(bad_csv)


def test_sla_breach_flags_per_domain() -> None:
    df = _make_pm_df(
        [
            _sample_row(cell_id="OK"),
            _sample_row(cell_id="ACC", rrc_conn_estab_att=1000, rrc_conn_estab_succ=985),
            _sample_row(cell_id="RET", abnormal_releases=8, total_releases=1000),
            _sample_row(cell_id="MOB", ho_att=500, ho_succ=485),
            _sample_row(cell_id="RF_RSRP", rsrp_dbm=-103.0),
            _sample_row(cell_id="RF_SINR", sinr_db=-1.5),
            _sample_row(cell_id="CAP", dl_prb_util_pct=88.0),
        ]
    )
    ev = evaluate_sla_compliance(aggregate_cell_kpis(df)).set_index("cell_id")

    assert ev.loc["OK", "sla_status"] == "PASS"
    assert ev.loc["OK", "sla_breach_count"] == 0

    assert bool(ev.loc["ACC", "breach_accessibility"]) is True
    assert ev.loc["ACC", "sla_status"] == "FAIL"

    assert bool(ev.loc["RET", "breach_retainability"]) is True
    assert bool(ev.loc["MOB", "breach_mobility"]) is True
    assert bool(ev.loc["RF_RSRP", "breach_rf_quality"]) is True
    assert bool(ev.loc["RF_SINR", "breach_rf_quality"]) is True
    assert bool(ev.loc["CAP", "breach_capacity"]) is True


def test_custom_sla_thresholds_override_defaults() -> None:
    df = _make_pm_df([_sample_row(dl_prb_util_pct=78.0)])
    agg = aggregate_cell_kpis(df)
    default_eval = evaluate_sla_compliance(agg, SLAThresholds())
    strict_eval = evaluate_sla_compliance(agg, SLAThresholds(dl_prb_util_max_pct=75.0))
    assert default_eval["sla_status"].iloc[0] == "PASS"
    assert strict_eval["sla_status"].iloc[0] == "FAIL"
    assert bool(strict_eval["breach_capacity"].iloc[0]) is True


def test_hourly_trends_ratio_of_sums() -> None:
    df = _make_pm_df(
        [
            _sample_row(
                timestamp="2026-12-21 00:00:00",
                cell_id="C1",
                rrc_conn_estab_att=100,
                rrc_conn_estab_succ=90,
            ),
            _sample_row(
                timestamp="2026-12-21 00:00:00",
                cell_id="C2",
                rrc_conn_estab_att=400,
                rrc_conn_estab_succ=400,
            ),
            _sample_row(
                timestamp="2026-12-21 01:00:00",
                cell_id="C1",
                dl_prb_util_pct=80.0,
            ),
        ]
    )
    trends = compute_hourly_trends(df)
    assert len(trends) == 2
    assert trends["cell_count"].iloc[0] == 2
    assert trends["rrc_setup_sr_pct"].iloc[0] == pytest.approx((490 / 500) * 100.0, abs=1e-9)
    assert trends["dl_prb_util_pct"].iloc[1] == pytest.approx(80.0, abs=1e-9)
