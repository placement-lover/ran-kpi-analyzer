"""CLI entry point for the 4G/5G RAN KPI Analyzer & Automated SLA Reporting Tool."""

from __future__ import annotations

import argparse
import time
from pathlib import Path

from src.generate_data import generate_synthetic_data
from src.kpi_engine import (
    SLAThresholds,
    aggregate_cell_kpis,
    compute_hourly_trends,
    compute_network_summary,
    compute_row_kpis,
    evaluate_sla_compliance,
    load_pm_data,
)
from src.report_builder import build_excel_dashboard, build_pptx_deck
from src.root_cause import classify_cells, evaluate_against_ground_truth


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="ran-kpi-analyzer",
        description="4G LTE / 5G NR RAN KPI Analyzer, Root-Cause Classifier & SLA Reporter",
    )
    parser.add_argument(
        "--generate-data",
        action="store_true",
        help="Generate synthetic 3GPP PM counter CSV and ground-truth fault JSON before analysis.",
    )
    parser.add_argument(
        "--input",
        type=Path,
        default=Path("data/synthetic_ran_pm_counters.csv"),
        help="Path to input PM counter CSV file.",
    )
    parser.add_argument(
        "--out",
        type=Path,
        default=Path("output"),
        help="Directory for generated Excel dashboard, PPTX deck, and chart PNGs.",
    )
    parser.add_argument(
        "--ground-truth",
        type=Path,
        default=Path("data/ground_truth_faults.json"),
        help="Optional path to ground-truth fault JSON for accuracy evaluation.",
    )
    parser.add_argument(
        "--seed",
        type=int,
        default=42,
        help="Deterministic seed used when --generate-data is set.",
    )
    return parser


def run_pipeline(
    *,
    input_path: Path,
    out_dir: Path,
    generate_data: bool = False,
    ground_truth_path: Path | None = None,
    seed: int = 42,
) -> dict[str, object]:
    """Execute the full RAN KPI analysis, classification, and reporting pipeline."""
    t0 = time.perf_counter()
    thresholds = SLAThresholds()
    gt_path = ground_truth_path or Path("data/ground_truth_faults.json")

    if generate_data:
        generate_synthetic_data(
            output_csv=input_path,
            ground_truth_json=gt_path,
            seed=seed,
        )

    raw_df = load_pm_data(input_path)
    row_kpis = compute_row_kpis(raw_df)
    cell_kpis = aggregate_cell_kpis(row_kpis)
    cell_eval = evaluate_sla_compliance(cell_kpis, thresholds=thresholds)
    classified = classify_cells(cell_eval, thresholds=thresholds)
    hourly_trends = compute_hourly_trends(row_kpis)
    summary = compute_network_summary(classified, raw_df=row_kpis)

    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = build_excel_dashboard(
        classified_df=classified,
        hourly_df=hourly_trends,
        summary=summary,
        output_path=out_dir / "RAN_KPI_Dashboard.xlsx",
        thresholds=thresholds,
    )
    pptx_path, chart_paths = build_pptx_deck(
        classified_df=classified,
        hourly_df=hourly_trends,
        summary=summary,
        output_path=out_dir / "Weekly_NDO_Optimization_Deck.pptx",
        thresholds=thresholds,
    )

    gt_metrics = None
    if gt_path.exists():
        gt_metrics = evaluate_against_ground_truth(classified, gt_path)

    runtime_sec = time.perf_counter() - t0
    return {
        "rows_processed": len(raw_df),
        "cells_analyzed": len(classified),
        "sla_breaches": summary["breaching_cells"],
        "healthy_cells": summary["healthy_cells"],
        "sla_pass_rate_pct": summary["sla_pass_rate_pct"],
        "xlsx_path": xlsx_path,
        "pptx_path": pptx_path,
        "chart_paths": chart_paths,
        "ground_truth_metrics": gt_metrics,
        "runtime_sec": runtime_sec,
    }


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)

    result = run_pipeline(
        input_path=args.input,
        out_dir=args.out,
        generate_data=args.generate_data,
        ground_truth_path=args.ground_truth,
        seed=args.seed,
    )

    print("=== RAN KPI Analyzer Execution Summary ===")
    print(f"Rows processed       : {result['rows_processed']:,}")
    print(f"Cells analyzed       : {result['cells_analyzed']}")
    print(
        f"SLA breaches detected: {result['sla_breaches']} "
        f"(Healthy: {result['healthy_cells']}, Pass Rate: {result['sla_pass_rate_pct']:.1f}%)"
    )
    gt = result["ground_truth_metrics"]
    if isinstance(gt, dict):
        print(
            f"Ground-truth accuracy: {gt['faults_detected']}/{gt['total_faults']} faults detected | "
            f"Accuracy={gt['accuracy'] * 100:.1f}% | "
            f"Macro P={gt['macro_precision'] * 100:.1f}% R={gt['macro_recall'] * 100:.1f}%"
        )
    print(f"Excel dashboard      : {result['xlsx_path']}")
    print(f"PowerPoint deck      : {result['pptx_path']}")
    print(f"Total runtime        : {result['runtime_sec']:.3f}s")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
