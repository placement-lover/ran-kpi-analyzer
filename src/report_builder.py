"""Automated Excel KPI dashboard and PowerPoint NDO optimization deck builder.

Generates:
1. ``RAN_KPI_Dashboard.xlsx`` (openpyxl) with 3 formatted tabs:
   - Executive_Summary
   - Cell_KPI_Diagnostics
   - Hourly_Trends (with embedded line charts for CSSR, DCR, DL PRB Util)
2. ``Weekly_NDO_Optimization_Deck.pptx`` (python-pptx + matplotlib) with 4 slides:
   - Slide 1: Title & Executive Network Health Summary
   - Slide 2: Top Degraded Cells & Automated Root-Cause Classification
   - Slide 3: Hourly Network KPI Trends (high-DPI PNG embedded)
   - Slide 4: Fault Distribution & Recommended NDO Parameter Actions
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.dates as mdates
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

from src.kpi_engine import SLAThresholds
from src.root_cause import (
    ALL_ROOT_CAUSES,
    RECOMMENDED_ACTIONS,
    ROOT_CAUSE_CAPACITY,
    ROOT_CAUSE_HEALTHY,
    ROOT_CAUSE_INTERFERENCE,
    ROOT_CAUSE_MOBILITY,
    ROOT_CAUSE_WEAK_COVERAGE,
)

# Palette (corporate telecom navy + slate + RAG semantic fills)
NAVY_HEX = "1B365D"
BLUE_HEX = "0078D4"
SLATE_HEX = "4A607A"
ZEBRA_HEX = "F4F7FA"
CARD_BG_HEX = "F2F5F9"
BORDER_HEX = "CFD8E3"

GREEN_FILL_HEX = "D9F2E6"
GREEN_TEXT_HEX = "0B6B3A"
AMBER_FILL_HEX = "FFF3CD"
AMBER_TEXT_HEX = "8A5A00"
RED_FILL_HEX = "FADBD8"
RED_TEXT_HEX = "922B21"

CAUSE_COLORS_HEX = {
    ROOT_CAUSE_WEAK_COVERAGE: "#D9534F",
    ROOT_CAUSE_INTERFERENCE: "#E67E22",
    ROOT_CAUSE_CAPACITY: "#8E44AD",
    ROOT_CAUSE_MOBILITY: "#2980B9",
    ROOT_CAUSE_HEALTHY: "#1E8449",
}

THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_HEX),
    right=Side(style="thin", color=BORDER_HEX),
    top=Side(style="thin", color=BORDER_HEX),
    bottom=Side(style="thin", color=BORDER_HEX),
)


def _rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _apply_header_style(cell: Any, font_size: int = 10) -> None:
    cell.fill = PatternFill(start_color=NAVY_HEX, end_color=NAVY_HEX, fill_type="solid")
    cell.font = Font(name="Calibri", size=font_size, bold=True, color="FFFFFF")
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = THIN_BORDER


def _autofit_columns(ws: Any, min_width: int = 10, max_width: int = 44) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        max_len = 0
        for row_idx in range(1, ws.max_row + 1):
            cell = ws.cell(row=row_idx, column=col_idx)
            # Skip merged banner rows when measuring widths
            if cell.coordinate in ws.merged_cells:
                continue
            val = cell.value
            if val is None:
                continue
            text = str(val)
            longest_line = max((len(line) for line in text.splitlines()), default=0)
            max_len = max(max_len, longest_line)
        ws.column_dimensions[letter].width = max(min_width, min(max_width, max_len + 3))


def _add_rag_rules(
    ws: Any,
    cell_range: str,
    *,
    good_op: str,
    good_val: str,
    amber_low: str,
    amber_high: str,
    bad_op: str,
    bad_val: str,
) -> None:
    green_fill = PatternFill(start_color=GREEN_FILL_HEX, end_color=GREEN_FILL_HEX, fill_type="solid")
    green_font = Font(color=GREEN_TEXT_HEX, bold=True)
    amber_fill = PatternFill(start_color=AMBER_FILL_HEX, end_color=AMBER_FILL_HEX, fill_type="solid")
    amber_font = Font(color=AMBER_TEXT_HEX, bold=True)
    red_fill = PatternFill(start_color=RED_FILL_HEX, end_color=RED_FILL_HEX, fill_type="solid")
    red_font = Font(color=RED_TEXT_HEX, bold=True)

    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator=good_op, formula=[good_val], fill=green_fill, font=green_font),
    )
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(
            operator="between",
            formula=[amber_low, amber_high],
            fill=amber_fill,
            font=amber_font,
        ),
    )
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator=bad_op, formula=[bad_val], fill=red_fill, font=red_font),
    )


def _add_status_rag_rules(ws: Any, cell_range: str) -> None:
    green_fill = PatternFill(start_color=GREEN_FILL_HEX, end_color=GREEN_FILL_HEX, fill_type="solid")
    green_font = Font(color=GREEN_TEXT_HEX, bold=True)
    red_fill = PatternFill(start_color=RED_FILL_HEX, end_color=RED_FILL_HEX, fill_type="solid")
    red_font = Font(color=RED_TEXT_HEX, bold=True)
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=['"PASS"'], fill=green_fill, font=green_font),
    )
    ws.conditional_formatting.add(
        cell_range,
        CellIsRule(operator="equal", formula=['"FAIL"'], fill=red_fill, font=red_font),
    )


def _safe_cell_value(val: Any) -> Any:
    if pd.isna(val):
        return None
    if isinstance(val, (np.integer,)):
        return int(val)
    if isinstance(val, (np.floating,)):
        return float(val)
    return val


def _apply_kpi_table_rag(
    ws: Any, header_row: int, start_row: int, end_row: int, col_map: dict[str, int], cfg: SLAThresholds
) -> None:
    if end_row < start_row:
        return
    if "rrc_setup_sr_pct" in col_map:
        col = get_column_letter(col_map["rrc_setup_sr_pct"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="greaterThanOrEqual",
            good_val="99.3",
            amber_low=str(cfg.rrc_setup_sr_min_pct),
            amber_high="99.299",
            bad_op="lessThan",
            bad_val=str(cfg.rrc_setup_sr_min_pct),
        )
    if "cssr_pct" in col_map:
        col = get_column_letter(col_map["cssr_pct"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="greaterThanOrEqual",
            good_val="98.9",
            amber_low=str(cfg.cssr_min_pct),
            amber_high="98.899",
            bad_op="lessThan",
            bad_val=str(cfg.cssr_min_pct),
        )
    if "dcr_pct" in col_map:
        col = get_column_letter(col_map["dcr_pct"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="lessThanOrEqual",
            good_val="0.35",
            amber_low="0.351",
            amber_high=str(cfg.dcr_max_pct),
            bad_op="greaterThan",
            bad_val=str(cfg.dcr_max_pct),
        )
    if "hosr_pct" in col_map:
        col = get_column_letter(col_map["hosr_pct"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="greaterThanOrEqual",
            good_val="98.5",
            amber_low=str(cfg.hosr_min_pct),
            amber_high="98.499",
            bad_op="lessThan",
            bad_val=str(cfg.hosr_min_pct),
        )
    if "rsrp_dbm_mean" in col_map:
        col = get_column_letter(col_map["rsrp_dbm_mean"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="greaterThanOrEqual",
            good_val="-95",
            amber_low=str(cfg.rsrp_min_dbm),
            amber_high="-95.01",
            bad_op="lessThan",
            bad_val=str(cfg.rsrp_min_dbm),
        )
    if "sinr_db_mean" in col_map:
        col = get_column_letter(col_map["sinr_db_mean"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="greaterThanOrEqual",
            good_val="5",
            amber_low=str(cfg.sinr_min_db),
            amber_high="4.99",
            bad_op="lessThan",
            bad_val=str(cfg.sinr_min_db),
        )
    if "dl_prb_util_pct_mean" in col_map:
        col = get_column_letter(col_map["dl_prb_util_pct_mean"])
        _add_rag_rules(
            ws,
            f"{col}{start_row}:{col}{end_row}",
            good_op="lessThanOrEqual",
            good_val="75",
            amber_low="75.01",
            amber_high=str(cfg.dl_prb_util_max_pct),
            bad_op="greaterThan",
            bad_val=str(cfg.dl_prb_util_max_pct),
        )
    if "sla_status" in col_map:
        col = get_column_letter(col_map["sla_status"])
        _add_status_rag_rules(ws, f"{col}{start_row}:{col}{end_row}")


def build_excel_dashboard(
    classified_df: pd.DataFrame,
    hourly_df: pd.DataFrame,
    summary: dict[str, Any],
    output_path: str | Path,
    thresholds: SLAThresholds | None = None,
) -> Path:
    """Create the formatted 3-tab Excel RAN KPI Dashboard."""
    cfg = thresholds or SLAThresholds()
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()

    # ------------------------------------------------------------------
    # Tab 1: Executive_Summary
    # ------------------------------------------------------------------
    ws_exec = wb.active
    ws_exec.title = "Executive_Summary"
    ws_exec.views.sheetView[0].showGridLines = True

    ws_exec.merge_cells("A1:P1")
    title_cell = ws_exec["A1"]
    title_cell.value = "4G LTE / 5G NR RAN KPI & SLA Compliance — Executive Summary"
    title_cell.fill = PatternFill(start_color=NAVY_HEX, end_color=NAVY_HEX, fill_type="solid")
    title_cell.font = Font(name="Calibri", size=16, bold=True, color="FFFFFF")
    title_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_exec.row_dimensions[1].height = 34

    date_min = hourly_df["timestamp"].min().strftime("%Y-%m-%d") if not hourly_df.empty else "N/A"
    date_max = hourly_df["timestamp"].max().strftime("%Y-%m-%d") if not hourly_df.empty else "N/A"
    ws_exec.merge_cells("A2:P2")
    sub_cell = ws_exec["A2"]
    sub_cell.value = (
        f"Reporting Window: {date_min} to {date_max}  |  "
        f"PM Records: {summary['total_rows']:,}  |  "
        f"Cells Analyzed: {summary['total_cells']}  |  "
        f"Overall SLA Pass Rate: {summary['sla_pass_rate_pct']:.1f}% "
        f"({summary['healthy_cells']}/{summary['total_cells']} Healthy)"
    )
    sub_cell.fill = PatternFill(start_color=BLUE_HEX, end_color=BLUE_HEX, fill_type="solid")
    sub_cell.font = Font(name="Calibri", size=10, italic=True, color="FFFFFF")
    sub_cell.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws_exec.row_dimensions[2].height = 22

    # Section: Network-Wide KPI Summary
    ws_exec["A4"] = "Network-Wide KPI Averages & SLA Compliance"
    ws_exec["A4"].font = Font(name="Calibri", size=12, bold=True, color=NAVY_HEX)

    kpi_headers = ["KPI Metric", "Network Value", "SLA Target", "Compliance Status"]
    for idx, text in enumerate(kpi_headers, start=1):
        c = ws_exec.cell(row=5, column=idx, value=text)
        _apply_header_style(c)
    ws_exec.row_dimensions[5].height = 24

    kpi_rows = [
        ("RRC Setup SR (%)", summary["rrc_setup_sr_pct"], f">= {cfg.rrc_setup_sr_min_pct:.1f}%", "PASS" if summary["rrc_setup_sr_pct"] >= cfg.rrc_setup_sr_min_pct else "FAIL", "0.00"),
        ("CSSR (%)", summary["cssr_pct"], f">= {cfg.cssr_min_pct:.1f}%", "PASS" if summary["cssr_pct"] >= cfg.cssr_min_pct else "FAIL", "0.00"),
        ("DCR (%)", summary["dcr_pct"], f"<= {cfg.dcr_max_pct:.1f}%", "PASS" if summary["dcr_pct"] <= cfg.dcr_max_pct else "FAIL", "0.00"),
        ("HOSR (%)", summary["hosr_pct"], f">= {cfg.hosr_min_pct:.1f}%", "PASS" if summary["hosr_pct"] >= cfg.hosr_min_pct else "FAIL", "0.00"),
        ("Avg RSRP (dBm)", summary["rsrp_dbm_mean"], f">= {cfg.rsrp_min_dbm:.0f} dBm", "PASS" if summary["rsrp_dbm_mean"] >= cfg.rsrp_min_dbm else "FAIL", "0.0"),
        ("Avg SINR (dB)", summary["sinr_db_mean"], f">= {cfg.sinr_min_db:.0f} dB", "PASS" if summary["sinr_db_mean"] >= cfg.sinr_min_db else "FAIL", "0.0"),
        ("Avg DL PRB Util (%)", summary["dl_prb_util_pct_mean"], f"<= {cfg.dl_prb_util_max_pct:.1f}%", "PASS" if summary["dl_prb_util_pct_mean"] <= cfg.dl_prb_util_max_pct else "FAIL", "0.0"),
        ("Avg DL Throughput (Mbps)", summary["dl_throughput_mbps_mean"], "Informational", "INFO", "0.0"),
        ("SLA Pass Rate (%)", summary["sla_pass_rate_pct"], "100.0%", "PASS" if summary["sla_pass_rate_pct"] == 100.0 else "ALERT", "0.0"),
    ]
    for offset, (label, val, target, status, num_fmt) in enumerate(kpi_rows):
        r = 6 + offset
        fill = PatternFill(start_color=ZEBRA_HEX, end_color=ZEBRA_HEX, fill_type="solid") if offset % 2 else None
        c1 = ws_exec.cell(row=r, column=1, value=label)
        c2 = ws_exec.cell(row=r, column=2, value=_safe_cell_value(val))
        c3 = ws_exec.cell(row=r, column=3, value=target)
        c4 = ws_exec.cell(row=r, column=4, value=status)
        c2.number_format = num_fmt
        for c in (c1, c2, c3, c4):
            c.border = THIN_BORDER
            c.font = Font(name="Calibri", size=10)
            c.alignment = Alignment(horizontal="center" if c.column > 1 else "left", vertical="center")
            if fill:
                c.fill = fill
    _add_status_rag_rules(ws_exec, "D6:D14")
    ws_exec.conditional_formatting.add(
        "D6:D14",
        CellIsRule(
            operator="equal",
            formula=['"ALERT"'],
            fill=PatternFill(start_color=AMBER_FILL_HEX, end_color=AMBER_FILL_HEX, fill_type="solid"),
            font=Font(color=AMBER_TEXT_HEX, bold=True),
        ),
    )

    # Section: Fault Breakdown table (side-by-side in columns F:I)
    ws_exec["F4"] = "Root-Cause Fault Breakdown"
    ws_exec["F4"].font = Font(name="Calibri", size=12, bold=True, color=NAVY_HEX)
    fb_headers = ["Root Cause", "Cells", "% of Network", "Recommended NDO Action"]
    for idx, text in enumerate(fb_headers, start=6):
        c = ws_exec.cell(row=5, column=idx, value=text)
        _apply_header_style(c)
    ws_exec.merge_cells("I5:P5")
    for col_i in range(9, 17):
        _apply_header_style(ws_exec.cell(row=5, column=col_i))

    cause_counts = classified_df["primary_root_cause"].value_counts().to_dict() if not classified_df.empty else {}
    total_cells_denom = max(summary["total_cells"], 1)
    for offset, cause in enumerate(ALL_ROOT_CAUSES):
        r = 6 + offset
        cnt = int(cause_counts.get(cause, 0))
        pct = (cnt / total_cells_denom) * 100.0
        ws_exec.merge_cells(start_row=r, start_column=9, end_row=r, end_column=16)
        c_cause = ws_exec.cell(row=r, column=6, value=cause)
        c_cnt = ws_exec.cell(row=r, column=7, value=cnt)
        c_pct = ws_exec.cell(row=r, column=8, value=pct)
        c_act = ws_exec.cell(row=r, column=9, value=RECOMMENDED_ACTIONS[cause])
        c_pct.number_format = "0.0"
        c_cause.font = Font(name="Calibri", size=10, bold=True)
        c_cnt.alignment = Alignment(horizontal="center", vertical="center")
        c_pct.alignment = Alignment(horizontal="center", vertical="center")
        c_act.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        for col_i in range(6, 17):
            cell_obj = ws_exec.cell(row=r, column=col_i)
            cell_obj.border = THIN_BORDER
            if offset % 2:
                cell_obj.fill = PatternFill(start_color=ZEBRA_HEX, end_color=ZEBRA_HEX, fill_type="solid")
        ws_exec.row_dimensions[r].height = 28

    # Section: Worst-10 Degraded Cells table
    ws_exec["A16"] = "Worst-10 Degraded Cells (Ranked by Severity Score)"
    ws_exec["A16"].font = Font(name="Calibri", size=12, bold=True, color=NAVY_HEX)

    worst_cols: list[tuple[str, str, str]] = [
        ("rank", "Rank", "0"),
        ("cell_id", "Cell ID", "@"),
        ("site_id", "Site", "@"),
        ("sector", "Sector", "0"),
        ("rat", "RAT", "@"),
        ("rrc_setup_sr_pct", "RRC SR (%)", "0.00"),
        ("cssr_pct", "CSSR (%)", "0.00"),
        ("dcr_pct", "DCR (%)", "0.00"),
        ("hosr_pct", "HOSR (%)", "0.00"),
        ("rsrp_dbm_mean", "RSRP (dBm)", "0.0"),
        ("sinr_db_mean", "SINR (dB)", "0.0"),
        ("dl_prb_util_pct_mean", "DL PRB (%)", "0.0"),
        ("dl_throughput_mbps_mean", "DL Tput (Mbps)", "0.0"),
        ("sla_status", "SLA Status", "@"),
        ("primary_root_cause", "Primary Root Cause", "@"),
        ("severity_score", "Severity", "0.0"),
    ]
    header_row = 17
    col_map: dict[str, int] = {}
    for col_idx, (key, title, _) in enumerate(worst_cols, start=1):
        c = ws_exec.cell(row=header_row, column=col_idx, value=title)
        _apply_header_style(c)
        col_map[key] = col_idx
    ws_exec.row_dimensions[header_row].height = 28

    worst_10 = (
        classified_df.sort_values(
            ["severity_score", "sla_breach_count", "dcr_pct"],
            ascending=[False, False, False],
        )
        .head(10)
        .reset_index(drop=True)
    )
    for idx, row in worst_10.iterrows():
        r = header_row + 1 + idx
        fill = PatternFill(start_color=ZEBRA_HEX, end_color=ZEBRA_HEX, fill_type="solid") if idx % 2 else None
        for col_idx, (key, _, fmt) in enumerate(worst_cols, start=1):
            val = idx + 1 if key == "rank" else _safe_cell_value(row[key])
            cell = ws_exec.cell(row=r, column=col_idx, value=val)
            cell.number_format = fmt
            cell.border = THIN_BORDER
            cell.font = Font(name="Calibri", size=10)
            cell.alignment = Alignment(
                horizontal="left" if key in ("cell_id", "primary_root_cause") else "center",
                vertical="center",
            )
            if fill:
                cell.fill = fill
        ws_exec.row_dimensions[r].height = 20

    _apply_kpi_table_rag(ws_exec, header_row, header_row + 1, header_row + len(worst_10), col_map, cfg)
    ws_exec.freeze_panes = "A18"
    _autofit_columns(ws_exec, min_width=10, max_width=28)
    ws_exec.column_dimensions["A"].width = 24
    ws_exec.column_dimensions["F"].width = 21
    ws_exec.column_dimensions["O"].width = 21

    # ------------------------------------------------------------------
    # Tab 2: Cell_KPI_Diagnostics
    # ------------------------------------------------------------------
    ws_diag = wb.create_sheet(title="Cell_KPI_Diagnostics")
    diag_cols: list[tuple[str, str, str]] = [
        ("cell_id", "Cell ID", "@"),
        ("site_id", "Site ID", "@"),
        ("sector", "Sector", "0"),
        ("rat", "RAT", "@"),
        ("sample_count", "Hours", "0"),
        ("rrc_setup_sr_pct", "RRC SR (%)", "0.00"),
        ("erab_setup_sr_pct", "ERAB SR (%)", "0.00"),
        ("cssr_pct", "CSSR (%)", "0.00"),
        ("dcr_pct", "DCR (%)", "0.00"),
        ("hosr_pct", "HOSR (%)", "0.00"),
        ("rsrp_dbm_mean", "RSRP Mean (dBm)", "0.0"),
        ("rsrp_dbm_p10", "RSRP P10 (dBm)", "0.0"),
        ("rsrp_dbm_p90", "RSRP P90 (dBm)", "0.0"),
        ("rsrq_db_mean", "RSRQ Mean (dB)", "0.0"),
        ("sinr_db_mean", "SINR Mean (dB)", "0.0"),
        ("sinr_db_p10", "SINR P10 (dB)", "0.0"),
        ("sinr_db_p90", "SINR P90 (dB)", "0.0"),
        ("dl_prb_util_pct_mean", "DL PRB Mean (%)", "0.0"),
        ("dl_prb_util_pct_p90", "DL PRB P90 (%)", "0.0"),
        ("dl_throughput_mbps_mean", "DL Tput Mean (Mbps)", "0.0"),
        ("dl_throughput_mbps_p10", "DL Tput P10 (Mbps)", "0.0"),
        ("dl_throughput_mbps_p90", "DL Tput P90 (Mbps)", "0.0"),
        ("sla_status", "SLA Status", "@"),
        ("sla_breached_domains", "Breached Domains", "@"),
        ("primary_root_cause", "Primary Root Cause", "@"),
        ("root_cause_confidence", "Confidence", "@"),
        ("diagnostic_evidence", "Diagnostic Evidence", "@"),
        ("recommended_action", "Recommended NDO Action", "@"),
    ]
    diag_col_map: dict[str, int] = {}
    for col_idx, (key, title, _) in enumerate(diag_cols, start=1):
        c = ws_diag.cell(row=1, column=col_idx, value=title)
        _apply_header_style(c)
        diag_col_map[key] = col_idx
    ws_diag.row_dimensions[1].height = 30

    diag_sorted = classified_df.sort_values(
        ["sla_status", "severity_score", "cell_id"], ascending=[True, False, True]
    ).reset_index(drop=True)
    for idx, row in diag_sorted.iterrows():
        r = 2 + idx
        fill = PatternFill(start_color=ZEBRA_HEX, end_color=ZEBRA_HEX, fill_type="solid") if idx % 2 else None
        for col_idx, (key, _, fmt) in enumerate(diag_cols, start=1):
            c = ws_diag.cell(row=r, column=col_idx, value=_safe_cell_value(row[key]))
            c.number_format = fmt
            c.border = THIN_BORDER
            c.font = Font(name="Calibri", size=10)
            wrap = key in ("recommended_action", "diagnostic_evidence", "sla_breached_domains")
            c.alignment = Alignment(
                horizontal="left" if wrap or key in ("cell_id", "primary_root_cause") else "center",
                vertical="center",
                wrap_text=wrap,
            )
            if fill:
                c.fill = fill
        ws_diag.row_dimensions[r].height = 30

    last_diag_row = 1 + len(diag_sorted)
    last_diag_col = get_column_letter(len(diag_cols))
    _apply_kpi_table_rag(ws_diag, 1, 2, last_diag_row, diag_col_map, cfg)
    ws_diag.auto_filter.ref = f"A1:{last_diag_col}{last_diag_row}"
    ws_diag.freeze_panes = "B2"
    _autofit_columns(ws_diag, min_width=11, max_width=40)
    ws_diag.column_dimensions[get_column_letter(diag_col_map["recommended_action"])].width = 48

    # ------------------------------------------------------------------
    # Tab 3: Hourly_Trends + embedded openpyxl line charts
    # ------------------------------------------------------------------
    ws_tr = wb.create_sheet(title="Hourly_Trends")
    trend_cols: list[tuple[str, str, str]] = [
        ("timestamp", "Timestamp", "yyyy-mm-dd hh:mm"),
        ("cell_count", "Active Cells", "0"),
        ("rrc_setup_sr_pct", "RRC SR (%)", "0.00"),
        ("erab_setup_sr_pct", "ERAB SR (%)", "0.00"),
        ("cssr_pct", "CSSR (%)", "0.00"),
        ("dcr_pct", "DCR (%)", "0.000"),
        ("hosr_pct", "HOSR (%)", "0.00"),
        ("rsrp_dbm", "Avg RSRP (dBm)", "0.00"),
        ("rsrq_db", "Avg RSRQ (dB)", "0.00"),
        ("sinr_db", "Avg SINR (dB)", "0.00"),
        ("dl_prb_util_pct", "DL PRB Util (%)", "0.00"),
        ("ul_prb_util_pct", "UL PRB Util (%)", "0.00"),
        ("dl_throughput_mbps", "DL Throughput (Mbps)", "0.00"),
    ]
    trend_col_map: dict[str, int] = {}
    for col_idx, (key, title, _) in enumerate(trend_cols, start=1):
        c = ws_tr.cell(row=1, column=col_idx, value=title)
        _apply_header_style(c)
        trend_col_map[key] = col_idx
    ws_tr.row_dimensions[1].height = 28

    for idx, row in hourly_df.reset_index(drop=True).iterrows():
        r = 2 + idx
        fill = PatternFill(start_color=ZEBRA_HEX, end_color=ZEBRA_HEX, fill_type="solid") if idx % 2 else None
        for col_idx, (key, _, fmt) in enumerate(trend_cols, start=1):
            val = row[key]
            if key == "timestamp" and isinstance(val, pd.Timestamp):
                val = val.to_pydatetime()
            else:
                val = _safe_cell_value(val)
            c = ws_tr.cell(row=r, column=col_idx, value=val)
            c.number_format = fmt
            c.border = THIN_BORDER
            c.font = Font(name="Calibri", size=9.5)
            c.alignment = Alignment(horizontal="center", vertical="center")
            if fill:
                c.fill = fill

    last_tr_row = 1 + len(hourly_df)
    ws_tr.freeze_panes = "B2"
    ws_tr.auto_filter.ref = f"A1:{get_column_letter(len(trend_cols))}{last_tr_row}"
    _autofit_columns(ws_tr, min_width=12, max_width=24)

    if last_tr_row >= 2:
        cats = Reference(ws_tr, min_col=1, min_row=2, max_row=last_tr_row)
        chart_specs = [
            ("cssr_pct", "Network CSSR (%) — Hourly Trend", "CSSR (%)", "0078D4", "O2"),
            ("dcr_pct", "Network DCR (%) — Hourly Trend", "DCR (%)", "C0392B", "O18"),
            ("dl_prb_util_pct", "Network DL PRB Utilization (%) — Hourly Trend", "DL PRB (%)", "1E8449", "O34"),
        ]
        for key, title, y_label, hex_color, anchor in chart_specs:
            chart = LineChart()
            chart.title = title
            chart.style = 10
            chart.y_axis.title = y_label
            chart.x_axis.title = "Hour"
            chart.x_axis.number_format = "mm-dd"
            chart.x_axis.tickLblPos = "low"
            chart.height = 7.5
            chart.width = 20
            chart.legend = None
            data_ref = Reference(
                ws_tr,
                min_col=trend_col_map[key],
                min_row=1,
                max_row=last_tr_row,
            )
            chart.add_data(data_ref, titles_from_data=True)
            chart.set_categories(cats)
            chart.series[0].graphicalProperties.line.solidFill = hex_color
            chart.series[0].graphicalProperties.line.width = 22000
            ws_tr.add_chart(chart, anchor)

    wb.save(out_file)
    return out_file


def _render_hourly_trend_chart(
    hourly_df: pd.DataFrame, output_png: Path, thresholds: SLAThresholds
) -> Path:
    """Render high-DPI 3-panel Matplotlib figure for Slide 3."""
    fig, axes = plt.subplots(3, 1, figsize=(11.8, 5.4), sharex=True, dpi=200)
    fig.patch.set_facecolor("#FFFFFF")
    ts = hourly_df["timestamp"]

    panels = [
        ("cssr_pct", "CSSR (%)", "#0078D4", thresholds.cssr_min_pct, "SLA Min 98.5%"),
        ("dcr_pct", "DCR (%)", "#C0392B", thresholds.dcr_max_pct, "SLA Max 0.5%"),
        ("dl_prb_util_pct", "DL PRB Util (%)", "#1E8449", thresholds.dl_prb_util_max_pct, "SLA Max 85%"),
    ]

    for ax, (col, ylabel, color, thresh, thresh_label) in zip(axes, panels):
        ax.plot(ts, hourly_df[col], color=color, linewidth=1.8, label=f"Network {ylabel}")
        ax.axhline(thresh, color="#6C7A89", linestyle="--", linewidth=1.1, label=thresh_label)
        ax.set_ylabel(ylabel, fontsize=10, fontweight="bold", color="#1B365D")
        ax.grid(True, linestyle=":", alpha=0.55, color="#B0BEC5")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.legend(
            loc="lower right",
            bbox_to_anchor=(1.0, 1.02),
            ncol=2,
            fontsize=8,
            frameon=True,
            facecolor="#F8FAFC",
            edgecolor="#CFD8E3",
        )

        # Keep threshold line clearly visible in vertical framing
        ymin, ymax = ax.get_ylim()
        pad = max((ymax - ymin) * 0.15, 0.05)
        ax.set_ylim(min(ymin, thresh) - pad, max(ymax, thresh) + pad)

    axes[0].set_title(
        "7-Day Hourly Network KPI Trends (30 Cells · 4G LTE & 5G NR)",
        fontsize=12.5,
        fontweight="bold",
        color="#1B365D",
        pad=22,
    )
    axes[-1].xaxis.set_major_locator(mdates.DayLocator())
    axes[-1].xaxis.set_major_formatter(mdates.DateFormatter("%b %d"))
    axes[-1].set_xlabel("Date (Hourly Buckets)", fontsize=10, fontweight="bold", color="#1B365D")

    fig.tight_layout()
    output_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output_png, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return output_png


def _render_fault_distribution_chart(classified_df: pd.DataFrame, output_png: Path) -> Path:
    """Render high-DPI horizontal bar chart of root-cause fault distribution for Slide 4."""
    counts = classified_df["primary_root_cause"].value_counts().to_dict() if not classified_df.empty else {}
    labels = list(ALL_ROOT_CAUSES)
    values = [int(counts.get(lbl, 0)) for lbl in labels]
    colors = [CAUSE_COLORS_HEX[lbl] for lbl in labels]

    fig, ax = plt.subplots(figsize=(5.6, 4.4), dpi=200)
    fig.patch.set_facecolor("#FFFFFF")
    y_pos = np.arange(len(labels))
    bars = ax.barh(y_pos, values, color=colors, edgecolor="#FFFFFF", height=0.62)

    ax.set_yticks(y_pos)
    ax.set_yticklabels(labels, fontsize=10, fontweight="bold", color="#1B365D")
    ax.invert_yaxis()
    ax.set_xlabel("Number of Cells", fontsize=10, fontweight="bold", color="#1B365D")
    ax.set_title("Cell Classification Breakdown (n = 30)", fontsize=11.5, fontweight="bold", color="#1B365D", pad=10)
    ax.set_xlim(0, max(max(values, default=1) + 8.5, 10))
    ax.grid(axis="x", linestyle=":", alpha=0.55, color="#B0BEC5")
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)

    total = max(sum(values), 1)
    for bar, val in zip(bars, values):
        pct = (val / total) * 100.0
        ax.text(
            bar.get_width() + 0.4,
            bar.get_y() + bar.get_height() / 2,
            f"{val} ({pct:.1f}%)",
            va="center",
            ha="left",
            fontsize=9,
            fontweight="bold",
            color="#1B365D",
        )

    fig.tight_layout()
    output_png.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(output_png, dpi=200, bbox_inches="tight", facecolor="#FFFFFF")
    plt.close(fig)
    return output_png


def _add_slide_header(slide: Any, title: str, subtitle: str) -> None:
    band = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.95))
    band.fill.solid()
    band.fill.fore_color.rgb = _rgb(NAVY_HEX)
    band.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.95), Inches(13.333), Inches(0.06))
    accent.fill.solid()
    accent.fill.fore_color.rgb = _rgb(BLUE_HEX)
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.16), Inches(12.2), Inches(0.45))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = "Calibri"
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = _rgb("FFFFFF")

    sb = slide.shapes.add_textbox(Inches(0.5), Inches(0.58), Inches(12.2), Inches(0.3))
    sf = sb.text_frame
    sp = sf.paragraphs[0]
    sp.text = subtitle
    sp.font.name = "Calibri"
    sp.font.size = Pt(11)
    sp.font.color.rgb = _rgb("D6E4F0")


def _add_kpi_card(
    slide: Any, left: float, top: float, width: float, height: float, label: str, value: str, subtext: str, accent_hex: str
) -> None:
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.fill.solid()
    card.fill.fore_color.rgb = _rgb(CARD_BG_HEX)
    card.line.color.rgb = _rgb(BORDER_HEX)
    card.line.width = Pt(1)

    stripe = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.09), Inches(height))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = _rgb(accent_hex)
    stripe.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(left + 0.18), Inches(top + 0.15), Inches(width - 0.25), Inches(height - 0.25))
    tf = tb.text_frame
    tf.word_wrap = True

    p_lbl = tf.paragraphs[0]
    p_lbl.text = label
    p_lbl.font.name = "Calibri"
    p_lbl.font.size = Pt(11)
    p_lbl.font.bold = True
    p_lbl.font.color.rgb = _rgb(SLATE_HEX)

    p_val = tf.add_paragraph()
    p_val.text = value
    p_val.font.name = "Calibri"
    p_val.font.size = Pt(24)
    p_val.font.bold = True
    p_val.font.color.rgb = _rgb(NAVY_HEX)
    p_val.space_before = Pt(4)

    p_sub = tf.add_paragraph()
    p_sub.text = subtext
    p_sub.font.name = "Calibri"
    p_sub.font.size = Pt(9.5)
    p_sub.font.color.rgb = _rgb(SLATE_HEX)
    p_sub.space_before = Pt(2)


def build_pptx_deck(
    classified_df: pd.DataFrame,
    hourly_df: pd.DataFrame,
    summary: dict[str, Any],
    output_path: str | Path,
    thresholds: SLAThresholds | None = None,
) -> tuple[Path, list[Path]]:
    """Create the 4-slide executive PowerPoint NDO optimization deck."""
    cfg = thresholds or SLAThresholds()
    out_file = Path(output_path)
    out_dir = out_file.parent
    out_dir.mkdir(parents=True, exist_ok=True)

    trends_png = _render_hourly_trend_chart(hourly_df, out_dir / "hourly_kpi_trends.png", cfg)
    dist_png = _render_fault_distribution_chart(classified_df, out_dir / "fault_distribution.png")

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    date_min = hourly_df["timestamp"].min().strftime("%Y-%m-%d") if not hourly_df.empty else "N/A"
    date_max = hourly_df["timestamp"].max().strftime("%Y-%m-%d") if not hourly_df.empty else "N/A"

    # ------------------------------------------------------------------
    # Slide 1: Title & Executive Network Health Summary
    # ------------------------------------------------------------------
    s1 = prs.slides.add_slide(blank_layout)
    hero = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(2.3))
    hero.fill.solid()
    hero.fill.fore_color.rgb = _rgb(NAVY_HEX)
    hero.line.fill.background()

    accent = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(2.3), Inches(13.333), Inches(0.08))
    accent.fill.solid()
    accent.fill.fore_color.rgb = _rgb(BLUE_HEX)
    accent.line.fill.background()

    tbox = s1.shapes.add_textbox(Inches(0.65), Inches(0.5), Inches(12.0), Inches(1.3))
    tf = tbox.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = "Weekly 4G/5G RAN KPI & NDO Optimization Review"
    p1.font.name = "Calibri"
    p1.font.size = Pt(32)
    p1.font.bold = True
    p1.font.color.rgb = _rgb("FFFFFF")

    p2 = tf.add_paragraph()
    p2.text = (
        f"Automated 3GPP PM Counter Analysis & SLA Compliance  |  "
        f"{date_min} to {date_max}  |  {summary['total_rows']:,} Hourly Records across {summary['total_cells']} Cells"
    )
    p2.font.name = "Calibri"
    p2.font.size = Pt(14)
    p2.font.color.rgb = _rgb("D6E4F0")
    p2.space_before = Pt(8)

    # SLA Pass Rate Highlight Banner Card
    banner = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(2.75), Inches(3.85), Inches(3.8))
    banner.fill.solid()
    banner.fill.fore_color.rgb = _rgb(NAVY_HEX)
    banner.line.fill.background()

    bt = s1.shapes.add_textbox(Inches(0.9), Inches(3.05), Inches(3.35), Inches(3.2))
    btf = bt.text_frame
    btf.word_wrap = True
    bp0 = btf.paragraphs[0]
    bp0.text = "OVERALL SLA PASS RATE"
    bp0.font.name = "Calibri"
    bp0.font.size = Pt(12)
    bp0.font.bold = True
    bp0.font.color.rgb = _rgb("A9CBE8")
    bp0.alignment = PP_ALIGN.CENTER

    bp1 = btf.add_paragraph()
    bp1.text = f"{summary['sla_pass_rate_pct']:.1f}%"
    bp1.font.name = "Calibri"
    bp1.font.size = Pt(48)
    bp1.font.bold = True
    bp1.font.color.rgb = _rgb("FFFFFF")
    bp1.alignment = PP_ALIGN.CENTER
    bp1.space_before = Pt(18)

    bp2 = btf.add_paragraph()
    bp2.text = f"{summary['healthy_cells']} / {summary['total_cells']} Cells Compliant"
    bp2.font.name = "Calibri"
    bp2.font.size = Pt(14)
    bp2.font.color.rgb = _rgb("7DCEA0")
    bp2.alignment = PP_ALIGN.CENTER
    bp2.space_before = Pt(14)

    bp3 = btf.add_paragraph()
    bp3.text = f"{summary['breaching_cells']} Cells Flagged for NDO Action\n4 Fault Categories Isolated"
    bp3.font.name = "Calibri"
    bp3.font.size = Pt(11.5)
    bp3.font.color.rgb = _rgb("D6E4F0")
    bp3.alignment = PP_ALIGN.CENTER
    bp3.space_before = Pt(16)

    # 6 KPI Scorecard Boxes (3 × 2 grid)
    cards = [
        ("RRC Setup SR", f"{summary['rrc_setup_sr_pct']:.2f}%", f"Target >= {cfg.rrc_setup_sr_min_pct:.1f}%", GREEN_TEXT_HEX if summary["rrc_setup_sr_pct"] >= cfg.rrc_setup_sr_min_pct else RED_TEXT_HEX),
        ("CSSR", f"{summary['cssr_pct']:.2f}%", f"Target >= {cfg.cssr_min_pct:.1f}%", GREEN_TEXT_HEX if summary["cssr_pct"] >= cfg.cssr_min_pct else RED_TEXT_HEX),
        ("Drop Call Rate (DCR)", f"{summary['dcr_pct']:.2f}%", f"Target <= {cfg.dcr_max_pct:.1f}%", GREEN_TEXT_HEX if summary["dcr_pct"] <= cfg.dcr_max_pct else RED_TEXT_HEX),
        ("Handover SR (HOSR)", f"{summary['hosr_pct']:.2f}%", f"Target >= {cfg.hosr_min_pct:.1f}%", GREEN_TEXT_HEX if summary["hosr_pct"] >= cfg.hosr_min_pct else RED_TEXT_HEX),
        ("Avg RSRP / SINR", f"{summary['rsrp_dbm_mean']:.1f} / {summary['sinr_db_mean']:.1f}", "dBm / dB (Target >= -100 / 0)", BLUE_HEX),
        ("Avg DL PRB / Tput", f"{summary['dl_prb_util_pct_mean']:.1f}% / {summary['dl_throughput_mbps_mean']:.0f}", "PRB (<=85%) / Mbps", BLUE_HEX),
    ]
    for idx, (lbl, val, sub, color) in enumerate(cards):
        col_i = idx % 3
        row_i = idx // 3
        _add_kpi_card(
            s1,
            left=4.85 + col_i * 2.68,
            top=2.75 + row_i * 2.0,
            width=2.48,
            height=1.78,
            label=lbl,
            value=val,
            subtext=sub,
            accent_hex=color,
        )

    ft1 = s1.shapes.add_textbox(Inches(0.65), Inches(6.95), Inches(12.0), Inches(0.35))
    fp1 = ft1.text_frame.paragraphs[0]
    fp1.text = "RAN KPI Analyzer · Automated 3GPP SLA & Root-Cause Reporting Pipeline"
    fp1.font.name = "Calibri"
    fp1.font.size = Pt(9.5)
    fp1.font.color.rgb = _rgb(SLATE_HEX)

    # ------------------------------------------------------------------
    # Slide 2: Top Degraded Cells & Automated Root-Cause Classification
    # ------------------------------------------------------------------
    s2 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s2,
        "Top Degraded Cells & Automated Root-Cause Classification",
        "SLA-breaching cells ranked by composite degradation severity score (top 10 shown)",
    )

    degraded = (
        classified_df.sort_values(
            ["sla_status", "severity_score", "cell_id"], ascending=[True, False, True]
        )
        .head(10)
        .reset_index(drop=True)
    )
    tbl_headers = ["Cell ID", "RAT", "RRC SR", "CSSR", "DCR", "HOSR", "RSRP", "SINR", "DL PRB", "Root Cause"]
    col_widths = [1.55, 1.0, 1.0, 1.0, 0.95, 1.0, 1.15, 0.95, 1.1, 2.63]
    rows_n = len(degraded) + 1
    table_shape = s2.shapes.add_table(rows_n, len(tbl_headers), Inches(0.5), Inches(1.45), Inches(sum(col_widths)), Inches(0.45 * rows_n))
    table = table_shape.table

    for ci, w in enumerate(col_widths):
        table.columns[ci].width = Inches(w)

    for ci, htext in enumerate(tbl_headers):
        cell = table.cell(0, ci)
        cell.text = htext
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(NAVY_HEX)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.font.name = "Calibri"
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = _rgb("FFFFFF")
        p.alignment = PP_ALIGN.CENTER

    for ri, row in degraded.iterrows():
        vals = [
            str(row["cell_id"]),
            str(row["rat"]),
            f"{row['rrc_setup_sr_pct']:.2f}%",
            f"{row['cssr_pct']:.2f}%",
            f"{row['dcr_pct']:.2f}%",
            f"{row['hosr_pct']:.2f}%",
            f"{row['rsrp_dbm_mean']:.1f}",
            f"{row['sinr_db_mean']:.1f}",
            f"{row['dl_prb_util_pct_mean']:.1f}%",
            str(row["primary_root_cause"]),
        ]
        bg = ZEBRA_HEX if ri % 2 else "FFFFFF"
        for ci, val in enumerate(vals):
            cell = table.cell(ri + 1, ci)
            cell.text = val
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if ci == 9 and val != ROOT_CAUSE_HEALTHY:
                cell.fill.fore_color.rgb = _rgb(CAUSE_COLORS_HEX.get(val, SLATE_HEX).lstrip("#"))
                txt_color = "FFFFFF"
                is_bold = True
            else:
                cell.fill.fore_color.rgb = _rgb(bg)
                txt_color = "1B365D"
                is_bold = ci == 0
            p = cell.text_frame.paragraphs[0]
            p.font.name = "Calibri"
            p.font.size = Pt(10)
            p.font.bold = is_bold
            p.font.color.rgb = _rgb(txt_color)
            p.alignment = PP_ALIGN.LEFT if ci == 0 else PP_ALIGN.CENTER

    note_s2 = s2.shapes.add_textbox(Inches(0.5), Inches(6.6), Inches(12.33), Inches(0.55))
    np_s2 = note_s2.text_frame.paragraphs[0]
    np_s2.text = (
        f"Key Finding: {summary['breaching_cells']} cells breach SLA thresholds — "
        f"all 4 fault signatures (Weak Coverage, Interference, Capacity Exhaustion, Mobility Drops) isolated cleanly across 4G LTE & 5G NR."
    )
    np_s2.font.name = "Calibri"
    np_s2.font.size = Pt(11)
    np_s2.font.italic = True
    np_s2.font.color.rgb = _rgb(SLATE_HEX)

    # ------------------------------------------------------------------
    # Slide 3: Hourly Network KPI Trends (Embedded high-DPI PNG)
    # ------------------------------------------------------------------
    s3 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s3,
        "Hourly Network KPI Trends (7-Day View)",
        "Diurnal busy-hour load variation vs. 3GPP Accessibility, Retainability, and Capacity SLA thresholds",
    )
    s3.shapes.add_picture(str(trends_png), Inches(0.55), Inches(1.22), width=Inches(12.2))

    # ------------------------------------------------------------------
    # Slide 4: Fault Distribution & Recommended NDO Parameter Actions
    # ------------------------------------------------------------------
    s4 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s4,
        "Fault Distribution & Recommended NDO Parameter Actions",
        "Actionable radio parameter tuning roadmap prioritized by SLA impact",
    )
    s4.shapes.add_picture(str(dist_png), Inches(0.45), Inches(1.55), width=Inches(5.65))

    cause_counts = classified_df["primary_root_cause"].value_counts().to_dict() if not classified_df.empty else {}
    action_rows = [
        (ROOT_CAUSE_WEAK_COVERAGE, int(cause_counts.get(ROOT_CAUSE_WEAK_COVERAGE, 0)), "RSRP / RRC SR", RECOMMENDED_ACTIONS[ROOT_CAUSE_WEAK_COVERAGE]),
        (ROOT_CAUSE_INTERFERENCE, int(cause_counts.get(ROOT_CAUSE_INTERFERENCE, 0)), "SINR / RSRQ", RECOMMENDED_ACTIONS[ROOT_CAUSE_INTERFERENCE]),
        (ROOT_CAUSE_CAPACITY, int(cause_counts.get(ROOT_CAUSE_CAPACITY, 0)), "DL PRB / Tput", RECOMMENDED_ACTIONS[ROOT_CAUSE_CAPACITY]),
        (ROOT_CAUSE_MOBILITY, int(cause_counts.get(ROOT_CAUSE_MOBILITY, 0)), "DCR / HOSR", RECOMMENDED_ACTIONS[ROOT_CAUSE_MOBILITY]),
    ]
    act_headers = ["Fault Class", "Cells", "KPI Focus", "Recommended NDO Action"]
    act_widths = [1.55, 0.65, 1.15, 3.25]
    act_tbl_shape = s4.shapes.add_table(5, 4, Inches(6.25), Inches(1.55), Inches(sum(act_widths)), Inches(4.55))
    act_tbl = act_tbl_shape.table
    for ci, w in enumerate(act_widths):
        act_tbl.columns[ci].width = Inches(w)

    for ci, htext in enumerate(act_headers):
        cell = act_tbl.cell(0, ci)
        cell.text = htext
        cell.fill.solid()
        cell.fill.fore_color.rgb = _rgb(NAVY_HEX)
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.font.name = "Calibri"
        p.font.size = Pt(10.5)
        p.font.bold = True
        p.font.color.rgb = _rgb("FFFFFF")
        p.alignment = PP_ALIGN.CENTER

    for ri, (cause, cnt, focus, action) in enumerate(action_rows):
        row_vals = [cause, str(cnt), focus, action]
        for ci, val in enumerate(row_vals):
            cell = act_tbl.cell(ri + 1, ci)
            cell.text = val
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.fill.solid()
            if ci == 0:
                cell.fill.fore_color.rgb = _rgb(CAUSE_COLORS_HEX[cause].lstrip("#"))
                tcol = "FFFFFF"
                bold = True
            else:
                cell.fill.fore_color.rgb = _rgb(ZEBRA_HEX if ri % 2 else "FFFFFF")
                tcol = NAVY_HEX
                bold = ci == 1
            p = cell.text_frame.paragraphs[0]
            p.font.name = "Calibri"
            p.font.size = Pt(9.5)
            p.font.bold = bold
            p.font.color.rgb = _rgb(tcol)
            p.alignment = PP_ALIGN.LEFT if ci == 3 else PP_ALIGN.CENTER

    ft4 = s4.shapes.add_textbox(Inches(6.25), Inches(6.3), Inches(6.6), Inches(0.55))
    fp4 = ft4.text_frame.paragraphs[0]
    fp4.text = "Next Step: Execute parameter changes in staged change window and re-evaluate 7-day PM counters."
    fp4.font.name = "Calibri"
    fp4.font.size = Pt(10.5)
    fp4.font.italic = True
    fp4.font.color.rgb = _rgb(SLATE_HEX)

    prs.save(out_file)
    return out_file, [trends_png, dist_png]
