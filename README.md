# ran-kpi-analyzer

Production-clean **4G LTE / 5G NR RAN KPI Analyzer, Root-Cause Classifier & Automated SLA Reporting Tool**.

Generates deterministic 3GPP-style hourly Performance Management (PM) counters across 10 multi-sector sites (30 cells, 7 days × 24 hours = 5,040 rows), computes mathematically accurate ratio-of-sums KPIs, evaluates configurable SLA thresholds, classifies RF/capacity/mobility root causes with concrete NDO engineering actions, and produces executive-ready Excel (`.xlsx`) and PowerPoint (`.pptx`) deliverables in under 1.5 seconds.

## Architecture

```text
ran-kpi-analyzer/
├── data/
│   ├── synthetic_ran_pm_counters.csv     # Generated 3GPP PM counters (5,040 rows)
│   └── ground_truth_faults.json          # Labeled fault metadata for automated verification
├── src/
│   ├── __init__.py
│   ├── generate_data.py                  # Deterministic LTE/5G NR PM counter generator
│   ├── kpi_engine.py                     # 3GPP KPI formulas & SLA threshold evaluator
│   ├── root_cause.py                     # Weighted RF root-cause classifier & NDO actions
│   └── report_builder.py                 # Formatted Excel dashboard + PowerPoint deck builder
├── tests/
│   ├── test_kpi_engine.py
│   ├── test_root_cause.py
│   └── test_pipeline.py
├── output/
│   ├── RAN_KPI_Dashboard.xlsx            # 3-tab executive workbook with RAG formatting & charts
│   ├── Weekly_NDO_Optimization_Deck.pptx # 4-slide executive review deck
│   ├── hourly_kpi_trends.png             # High-DPI 3-panel KPI trend figure
│   └── fault_distribution.png            # High-DPI root-cause breakdown chart
├── main.py                               # CLI entry point
├── requirements.txt
├── .gitignore
└── README.md
```

## 3GPP KPI Formulas

All cell-level and network-hourly aggregations use **ratio-of-sums** (never average-of-ratios) per 3GPP practice, with safe handling for zero denominators, `NaN`/missing counters, and empty slices.

| KPI | Formula |
| --- | --- |
| **RRC Setup SR (%)** | `(rrc_conn_estab_succ / rrc_conn_estab_att) × 100` |
| **ERAB Setup SR (%)** | `(erab_setup_succ / erab_setup_att) × 100` |
| **CSSR (%)** | `(rrc_conn_estab_succ / rrc_conn_estab_att) × (erab_setup_succ / erab_setup_att) × 100` |
| **DCR (%)** | `(abnormal_releases / total_releases) × 100` |
| **HOSR (%)** | `(ho_succ / ho_att) × 100` |
| **RF / Capacity Stats** | Mean, P10, and P90 of `rsrp_dbm`, `rsrq_db`, `sinr_db`, `dl_prb_util_pct`, `dl_throughput_mbps` |

## SLA Thresholds & Root-Cause Actions

Configurable via `SLAThresholds` in [`src/kpi_engine.py`](src/kpi_engine.py):

| Domain | SLA Breach Rule |
| --- | --- |
| **Accessibility** | `RRC Setup SR < 99.0%` or `CSSR < 98.5%` |
| **Retainability** | `DCR > 0.5%` |
| **Mobility** | `HOSR < 98.0%` |
| **RF Quality** | `RSRP < -100 dBm` or `SINR < 0 dB` |
| **Capacity** | `DL PRB Utilization > 85.0%` |

Rule-based classification in [`src/root_cause.py`](src/root_cause.py):

| Root Cause | Signature | Recommended NDO Action |
| --- | --- | --- |
| **Weak Coverage** | `RSRP < -105 dBm`, `RRC Setup SR < 97%` | Electrical tilt (RET) optimization (1–2° reduction), SSB/RS Tx power & feeder audit |
| **Interference** | `RSRP > -88 dBm`, `SINR < -1 dB`, `RSRQ < -14 dB` | PCI collision / mod-3 check, overshooting neighbor audit (uptilt/power reduction) |
| **Capacity Exhaustion** | Peak `DL PRB > 88%`, degraded DL throughput | Inter-frequency load balancing (IFLB), carrier aggregation (CA) tuning, expansion review |
| **Mobility Drops** | `DCR > 0.8%`, `HOSR < 95%` | A3 handover offset (3–5 dB) & Time-to-Trigger (160–320 ms) tuning, ANR audit |
| **Healthy** | All SLAs compliant | Continue routine automated PM counter monitoring |

## Quickstart & CLI Usage

```bash
python -m venv .venv
# Windows PowerShell
.\.venv\Scripts\Activate.ps1
# Linux / macOS
# source .venv/bin/activate

pip install -r requirements.txt

# Generate synthetic PM data and build Excel + PowerPoint reports
python main.py --generate-data --input data/synthetic_ran_pm_counters.csv --out output/

# Or analyze an existing PM counter CSV
python main.py --input data/synthetic_ran_pm_counters.csv --out output/

# Run automated test suite (32 unit & integration tests)
pytest -v
```

### Sample CLI Output

```text
=== RAN KPI Analyzer Execution Summary ===
Rows processed       : 5,040
Cells analyzed       : 30
SLA breaches detected: 8 (Healthy: 22, Pass Rate: 73.3%)
Ground-truth accuracy: 8/8 faults detected | Accuracy=100.0% | Macro P=100.0% R=100.0%
Excel dashboard      : output\RAN_KPI_Dashboard.xlsx
PowerPoint deck      : output\Weekly_NDO_Optimization_Deck.pptx
Total runtime        : 1.393s
```

### Generated Deliverables

- **`output/RAN_KPI_Dashboard.xlsx`**:
  - `Executive_Summary`: Network-wide KPI averages, SLA pass rate, root-cause breakdown, and Worst-10 Degraded Cells table with RAG conditional formatting and frozen panes.
  - `Cell_KPI_Diagnostics`: All 30 cells with full mean/P10/P90 RF metrics, SLA breach domains, root cause, diagnostic evidence, recommended action, and Excel AutoFilter.
  - `Hourly_Trends`: 168 hourly network-level rows with 3 embedded `openpyxl` line charts (`CSSR`, `DCR`, `DL PRB Utilization`).
- **`output/Weekly_NDO_Optimization_Deck.pptx`**:
  - Slide 1: Title & Executive Network Health Summary with KPI scorecards and overall SLA pass rate.
  - Slide 2: Top Degraded Cells & Automated Root-Cause Classification table.
  - Slide 3: 7-day Hourly Network KPI Trends (high-DPI Matplotlib chart).
  - Slide 4: Fault Distribution chart & Recommended NDO Parameter Actions matrix.

## Verification

- **32 / 32 `pytest` tests passing** with zero warnings covering exact 3GPP formulas, zero-division/NaN/empty edge cases, custom thresholds, deterministic generation invariants, 100% precision/recall against `data/ground_truth_faults.json`, and structural checks on both `.xlsx` and `.pptx` artifacts.

## License

MIT
