# Unified RTWP Processor + Rx Diversity Trend Analyzer

This application merges the supplied RTWP antenna processor and Rx diversity trend analyzer. It supports the two original input formats and avoids the intermediate RTWP Excel workbook when processing a sectioned CSV.

## Important: actual data-flow direction

The two originals do **not** connect in the order implied by “trend analyzer first, RTWP processor second”:

- The trend analyzer consumes an Excel worksheet containing `Period start time`, a carrier column, and `Rx diversity`. It emits a pivot/chart workbook.
- The RTWP processor consumes a sectioned CSV report containing an `RTWP (dBm)` section with `Radio module`, `Antenna/Port`, `RX carrier`, and timestamp columns. It emits a seven-column table.

The valid connection runs in the opposite direction:

```text
Sectioned RTWP CSV
    -> RTWP section extraction and antenna mapping
    -> in-memory DataFrame
    -> trend analyzer validation, filtering and pivots
    -> final trend Excel workbook + PNG charts
```

The RTWP processor's output columns map directly to the trend analyzer's aliases:

| RTWP processor output | Trend analyzer field |
|---|---|
| `Period start time` | timestamp |
| `LNCEL Name` | carrier |
| `RWTP Rx ant 1` ... `RWTP Rx ant 4` | optional antenna measurements |
| `Rx diversity` | diversity |

The processor's historical `RWTP` spelling is retained exactly and is recognized by the trend analyzer. The trend analyzer's pivot/chart workbook is not a sectioned RTWP CSV and is not passed to the RTWP parser.

## Requirements

Python 3.9+ and the packages in `requirements.txt`:

```bash
python -m pip install -r requirements.txt
```

No new third-party dependency was introduced. `openpyxl` remains necessary for reading legacy `.xlsx`/`.xlsm` inputs; `XlsxWriter` generates the final trend workbook.

## Usage

### Full pipeline from an RTWP CSV

```bash
python merged_rx_diversity_app.py "network_element_report.csv"
```

The application extracts only the `RTWP (dBm)` section, excludes PHYANT-only carriers, applies the original one-/two-radio-module mapping rules, calculates diversity, and passes the resulting DataFrame directly to trend analysis. It then prompts for carrier selection, an optional time window, and an optional RIC checkpoint filter.

### Trend-only analysis from an existing workbook

```bash
python merged_rx_diversity_app.py "processed_rtwp.xlsx"
```

`.xlsm` is also supported. The original header detection within the first 50 rows of `Sheet1` is retained.

### Output and logging options

```bash
python merged_rx_diversity_app.py "network_element_report.csv" --output-dir ./results
python merged_rx_diversity_app.py "network_element_report.csv" --log-file ./logs/skipped_rows.log
```

By default, the final `Rx_Diversity_Trend_<timestamp>.xlsx` workbook and carrier PNG charts are written beside the input file. The log defaults to `rx_diversity_skipped_rows.log` in the current working directory. The final workbook's `Sheet1` contains the seven-column RTWP processor result; each carrier worksheet contains the pivot, native Excel line chart, and source-data slice.

The former intermediate RTWP `.xlsx` is intentionally not created in CSV pipeline mode. This is the file hand-off eliminated by the merge.

## Tests

The tests use Python's standard `unittest` framework and exercise the RTWP stage, trend stage, legacy Excel input mode, and end-to-end in-memory hand-off:

```bash
python -m unittest -v test_merged_rx_diversity_app.py
```

## Module boundaries

- `read_input_csv`, `extract_rtwp_section`, `map_antenna_ports`, `process_rtwp_data`, `run_rtwp_stage`: independently testable RTWP stage.
- `prepare_trend_dataframe`, `load_input_dataframe`, `validate_measurements`, `apply_filters`, `build_pivot`, `write_output_workbook`: independently testable trend stage.
- `main`: CLI orchestration and input-mode selection.

An RTWP-stage error raises a clear exception and stops initial processing; the trend stage is not called with partial or malformed processor data.
