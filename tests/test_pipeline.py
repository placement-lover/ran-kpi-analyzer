"""Integration tests for data generation, CLI pipeline, Excel dashboard, and PPTX deck."""

from __future__ import annotations

import json
import subprocess
import sys
from pathlib import Path

import openpyxl
import pandas as pd
from pptx import Presentation

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from src.generate_data import CSV_COLUMNS, generate_synthetic_data


def test_generator_dimensions_and_schema(tmp_path: Path) -> None:
    csv_path = tmp_path / "pm.csv"
    gt_path = tmp_path / "gt.json"
    df, gt = generate_synthetic_data(output_csv=csv_path, ground_truth_json=gt_path, seed=42)

    assert len(df) == 5040
    assert list(df.columns) == CSV_COLUMNS
    assert df["site_id"].nunique() == 10
    assert df["cell_id"].nunique() == 30
    assert set(df["sector"].unique()) == {1, 2, 3}
    assert set(df["rat"].unique()) == {"4G_LTE", "5G_NR"}
    assert gt["metadata"]["total_rows"] == 5040
    assert gt["metadata"]["total_cells"] == 30
    assert csv_path.exists()
    assert gt_path.exists()


def test_generator_is_deterministic(tmp_path: Path) -> None:
    df1, gt1 = generate_synthetic_data(
        output_csv=tmp_path / "a.csv",
        ground_truth_json=tmp_path / "a.json",
        seed=123,
    )
    df2, gt2 = generate_synthetic_data(
        output_csv=tmp_path / "b.csv",
        ground_truth_json=tmp_path / "b.json",
        seed=123,
    )
    pd.testing.assert_frame_equal(df1, df2)
    assert gt1 == gt2


def test_generator_counter_invariants_and_no_nans(tmp_path: Path) -> None:
    df, _ = generate_synthetic_data(
        output_csv=tmp_path / "pm.csv",
        ground_truth_json=tmp_path / "gt.json",
        seed=42,
    )
    assert df.isna().sum().sum() == 0
    assert (df["rrc_conn_estab_succ"] <= df["rrc_conn_estab_att"]).all()
    assert (df["erab_setup_succ"] <= df["erab_setup_att"]).all()
    assert (df["abnormal_releases"] <= df["total_releases"]).all()
    assert (df["ho_succ"] <= df["ho_att"]).all()
    assert (df["dl_prb_util_pct"].between(0.0, 100.0)).all()
    assert (df["ul_prb_util_pct"].between(0.0, 100.0)).all()
    assert (df["dl_throughput_mbps"] > 0.0).all()


def test_generator_diurnal_traffic_pattern(tmp_path: Path) -> None:
    df, _ = generate_synthetic_data(
        output_csv=tmp_path / "pm.csv",
        ground_truth_json=tmp_path / "gt.json",
        seed=42,
    )
    df["hour"] = pd.to_datetime(df["timestamp"]).dt.hour
    hourly_att = df.groupby("hour")["rrc_conn_estab_att"].mean()
    # Evening busy hour (18:00-19:00) must clearly exceed overnight trough (03:00)
    assert hourly_att.loc[19] > hourly_att.loc[3] * 3.0


def test_ground_truth_json_schema(tmp_path: Path) -> None:
    gt_path = tmp_path / "gt.json"
    generate_synthetic_data(output_csv=tmp_path / "pm.csv", ground_truth_json=gt_path, seed=42)
    payload = json.loads(gt_path.read_text(encoding="utf-8"))
    assert "metadata" in payload and "faults" in payload
    assert len(payload["faults"]) == 8
    cause_counts = pd.Series([v["primary_root_cause"] for v in payload["faults"].values()]).value_counts()
    assert (cause_counts == 2).all()


def test_cli_end_to_end_generates_reports(tmp_path: Path) -> None:
    csv_path = tmp_path / "data" / "synthetic_ran_pm_counters.csv"
    gt_path = tmp_path / "data" / "ground_truth_faults.json"
    out_dir = tmp_path / "output"

    proc = subprocess.run(
        [
            sys.executable,
            str(ROOT / "main.py"),
            "--generate-data",
            "--input",
            str(csv_path),
            "--ground-truth",
            str(gt_path),
            "--out",
            str(out_dir),
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    assert "Rows processed       : 5,040" in proc.stdout
    assert "Cells analyzed       : 30" in proc.stdout
    assert "SLA breaches detected: 8" in proc.stdout
    assert "8/8 faults detected" in proc.stdout
    assert (out_dir / "RAN_KPI_Dashboard.xlsx").exists()
    assert (out_dir / "Weekly_NDO_Optimization_Deck.pptx").exists()
    assert (out_dir / "hourly_kpi_trends.png").exists()
    assert (out_dir / "fault_distribution.png").exists()


def test_excel_dashboard_structure_formatting_and_charts(tmp_path: Path) -> None:
    csv_path = tmp_path / "pm.csv"
    gt_path = tmp_path / "gt.json"
    out_dir = tmp_path / "out"
    subprocess.run(
        [
            sys.executable,
            str(ROOT / "main.py"),
            "--generate-data",
            "--input",
            str(csv_path),
            "--ground-truth",
            str(gt_path),
            "--out",
            str(out_dir),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    wb = openpyxl.load_workbook(out_dir / "RAN_KPI_Dashboard.xlsx")
    try:
        assert wb.sheetnames == ["Executive_Summary", "Cell_KPI_Diagnostics", "Hourly_Trends"]

        ws_exec = wb["Executive_Summary"]
        assert ws_exec.max_row >= 27
        assert ws_exec.freeze_panes is not None
        assert len(ws_exec.conditional_formatting) >= 7

        ws_diag = wb["Cell_KPI_Diagnostics"]
        assert ws_diag.max_row == 31  # 1 header + 30 cells
        assert ws_diag.freeze_panes is not None
        assert ws_diag.auto_filter.ref is not None
        assert len(ws_diag.conditional_formatting) >= 8

        ws_tr = wb["Hourly_Trends"]
        assert ws_tr.max_row == 169  # 1 header + 168 hours
        assert len(ws_tr._charts) == 3
        chart_titles = []
        for ch in ws_tr._charts:
            tx = ch.title.tx.rich.p[0].r[0].t
            chart_titles.append(tx)
        assert any("CSSR" in t for t in chart_titles)
        assert any("DCR" in t for t in chart_titles)
        assert any("DL PRB" in t for t in chart_titles)
    finally:
        wb.close()


def test_pptx_deck_slides_tables_and_images(tmp_path: Path) -> None:
    csv_path = tmp_path / "pm.csv"
    gt_path = tmp_path / "gt.json"
    out_dir = tmp_path / "out"
    subprocess.run(
        [
            sys.executable,
            str(ROOT / "main.py"),
            "--generate-data",
            "--input",
            str(csv_path),
            "--ground-truth",
            str(gt_path),
            "--out",
            str(out_dir),
        ],
        check=True,
        capture_output=True,
        text=True,
    )
    prs = Presentation(str(out_dir / "Weekly_NDO_Optimization_Deck.pptx"))
    assert len(prs.slides) == 4

    # Slide 1: executive summary text & scorecard shapes
    s1_text = "\n".join(s.text for s in prs.slides[0].shapes if s.has_text_frame)
    assert "OVERALL SLA PASS RATE" in s1_text
    assert "73.3%" in s1_text

    # Slide 2: degraded cells table (1 header + 10 cells, 10 cols)
    s2_tables = [s.table for s in prs.slides[1].shapes if s.has_table]
    assert len(s2_tables) == 1
    assert len(s2_tables[0].rows) == 11
    assert len(s2_tables[0].columns) == 10

    # Slide 3: embedded hourly trend PNG image
    s3_pics = [s for s in prs.slides[2].shapes if s.shape_type == 13]
    assert len(s3_pics) == 1

    # Slide 4: embedded fault distribution chart PNG + action table
    s4_pics = [s for s in prs.slides[3].shapes if s.shape_type == 13]
    s4_tables = [s.table for s in prs.slides[3].shapes if s.has_table]
    assert len(s4_pics) == 1
    assert len(s4_tables) == 1
    assert len(s4_tables[0].rows) == 5


def test_cli_runs_without_generate_data_flag(tmp_path: Path) -> None:
    csv_path = tmp_path / "existing.csv"
    gt_path = tmp_path / "existing_gt.json"
    out_dir = tmp_path / "out_reuse"
    generate_synthetic_data(output_csv=csv_path, ground_truth_json=gt_path, seed=42)

    proc = subprocess.run(
        [
            sys.executable,
            str(ROOT / "main.py"),
            "--input",
            str(csv_path),
            "--ground-truth",
            str(gt_path),
            "--out",
            str(out_dir),
        ],
        capture_output=True,
        text=True,
        check=True,
    )
    assert "Total runtime" in proc.stdout
    assert (out_dir / "RAN_KPI_Dashboard.xlsx").exists()
    assert (out_dir / "Weekly_NDO_Optimization_Deck.pptx").exists()
