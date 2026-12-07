#!/usr/bin/env python3
"""Streamlit UI for the unified RTWP + Rx Diversity Trend Analyzer.

Run locally:
    python -m pip install -r requirements.txt
    streamlit run main.py

Place this file in the same directory as merged_rx_diversity_app.py.

Accepted inputs:
    * Sectioned RTWP .csv: runs both processing stages, passing the RTWP
      processor's DataFrame directly to the trend analyzer in memory.
    * .xlsx/.xlsm: runs the original trend-analysis stage only.

The application generates the same final Excel workbook and matplotlib PNG
charts as the command-line application. No intermediate RTWP workbook is
created for CSV inputs.
"""

from __future__ import annotations

import hashlib
import io
import logging
import os
import shutil
import tempfile
import zipfile
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Optional, Tuple

import pandas as pd
import streamlit as st

import merged_rx_diversity_app as core


# ---------------------------------------------------------------------------
# Streamlit page setup and shared resources
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Telecom Rx Diversity Analyzer",
    page_icon="📡",
    layout="wide",
    initial_sidebar_state="expanded",
)


@st.cache_resource(show_spinner=False)
def _configure_shared_logging() -> str:
    """Configure one process-wide log destination for Streamlit sessions.

    The core processor uses Python's root logger. A single shared handler avoids
    repeatedly replacing root handlers on Streamlit's script reruns.
    """
    log_path = Path(tempfile.gettempdir()) / f"rx_diversity_streamlit_{os.getpid()}.log"
    core.configure_logging(log_path)
    return str(log_path)


# ---------------------------------------------------------------------------
# Input loading
# ---------------------------------------------------------------------------


def _load_uploaded_input(
    filename: str,
    file_bytes: bytes,
) -> Tuple[pd.DataFrame, pd.DataFrame, Dict[str, Any], Dict[str, Any]]:
    """Load either the complete CSV pipeline or the legacy Excel trend input.

    Returns:
        original: source table preserved in the final workbook
        data: validated/canonical trend measurements
        mapping: original-to-canonical column mapping
        summary: source-mode and, for CSV, RTWP processor statistics
    """
    suffix = Path(filename).suffix.lower()

    if suffix == ".csv":
        # Stage 1: parse and process the sectioned RTWP report.
        # Stage 2 receives this DataFrame directly; there is no XLSX hand-off.
        rtwp_result = core.run_rtwp_stage(io.BytesIO(file_bytes))
        original, data, mapping = core.load_input_dataframe(rtwp_result)
        summary = {
            "source_mode": "Full RTWP CSV pipeline",
            "processed_carriers": rtwp_result.attrs.get("processed_carriers", []),
            "excluded_phyant_carriers": rtwp_result.attrs.get(
                "excluded_phyant_carriers", []
            ),
            "timestamp_columns": rtwp_result.attrs.get("timestamp_columns", []),
            "rtwp_source_rows": rtwp_result.attrs.get("rtwp_source_rows", 0),
        }
        return original, data, mapping, summary

    if suffix in {".xlsx", ".xlsm"}:
        # Preserve the original header-detection behavior (first 50 rows of
        # Sheet1), while reading from uploaded bytes instead of a server path.
        preview_stream = io.BytesIO(file_bytes)
        header_row = core.detect_header_row(preview_stream, sheet_name="Sheet1")

        workbook_stream = io.BytesIO(file_bytes)
        original = pd.read_excel(
            workbook_stream,
            sheet_name="Sheet1",
            header=header_row,
            dtype=object,
        )
        original, data, mapping = core.prepare_trend_dataframe(
            original,
            header_row=header_row,
        )
        summary = {
            "source_mode": "Standalone Excel trend analysis",
            "header_row": header_row + 1,
        }
        return original, data, mapping, summary

    raise ValueError(
        "Unsupported input format. Upload a sectioned .csv, .xlsx or .xlsm file."
    )


def _parse_optional_datetime(value: str, field_label: str) -> Optional[pd.Timestamp]:
    """Parse the same DD.MM.YYYY HH:MM:SS format used by the CLI prompts."""
    value = value.strip()
    if not value:
        return None
    try:
        parsed = datetime.strptime(value, "%d.%m.%Y %H:%M:%S")
    except ValueError as exc:
        raise ValueError(
            f"{field_label} must use DD.MM.YYYY HH:MM:SS, "
            "for example 07.12.2026 14:30:00."
        ) from exc
    return pd.Timestamp(parsed)


def _make_download_bundle(
    workbook_path: Path,
    chart_paths: list[Path],
    log_path: Optional[Path] = None,
) -> bytes:
    """Package the final workbook and its PNG charts into one ZIP download."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.write(workbook_path, arcname=workbook_path.name)
        for chart_path in chart_paths:
            if chart_path.exists():
                archive.write(chart_path, arcname=f"charts/{chart_path.name}")
        # The log is intentionally not included: it is process-wide in
        # multi-session Streamlit deployments and may contain other sessions'
        # validation warnings.
    return buffer.getvalue()


def _clear_previous_workspace() -> None:
    """Remove a prior session workspace when a different file is uploaded."""
    previous = st.session_state.get("workspace_dir")
    if previous:
        shutil.rmtree(previous, ignore_errors=True)
    for key in (
        "loaded_signature",
        "original_df",
        "trend_df",
        "column_mapping",
        "input_summary",
        "workspace_dir",
        "generated_result",
    ):
        st.session_state.pop(key, None)


# ---------------------------------------------------------------------------
# User interface
# ---------------------------------------------------------------------------


def main() -> None:
    _configure_shared_logging()

    st.title("📡 Telecom Rx Diversity Trend Analyzer")
    st.caption(
        "Process sectioned RTWP reports and generate carrier-wise Rx diversity "
        "trend workbooks, or analyze an existing Excel trend workbook."
    )

    with st.expander("Supported inputs and processing flow", expanded=False):
        st.markdown(
            "**CSV:** RTWP section extraction → antenna branch mapping → "
            "Rx diversity calculation → in-memory trend analysis → final Excel workbook.\n\n"
            "**Excel:** Header detection in the first 50 rows of `Sheet1` → "
            "trend validation and filtering → final Excel workbook.\n\n"
            "For CSV inputs, no intermediate RTWP Excel file is created."
        )

    uploaded_file = st.file_uploader(
        "Upload input file",
        type=["csv", "xlsx", "xlsm"],
        help=(
            "Upload a sectioned RTWP CSV to run both stages, or an existing "
            "trend-input Excel workbook to run trend analysis only."
        ),
    )

    if uploaded_file is None:
        st.info("Upload a sectioned RTWP CSV or an existing .xlsx/.xlsm workbook to begin.")
        st.stop()

    file_bytes = uploaded_file.getvalue()
    signature = (uploaded_file.name, hashlib.sha256(file_bytes).hexdigest())

    if st.session_state.get("loaded_signature") != signature:
        _clear_previous_workspace()

    if st.button("Load and validate input", type="primary", use_container_width=False):
        previous_workspace = st.session_state.get("workspace_dir")
        if previous_workspace:
            shutil.rmtree(previous_workspace, ignore_errors=True)
        workspace = Path(tempfile.mkdtemp(prefix="rx_diversity_streamlit_"))
        try:
            with st.spinner("Reading and validating the uploaded data..."):
                original, data, mapping, summary = _load_uploaded_input(
                    uploaded_file.name,
                    file_bytes,
                )

            st.session_state["loaded_signature"] = signature
            st.session_state["original_df"] = original
            st.session_state["trend_df"] = data
            st.session_state["column_mapping"] = mapping
            st.session_state["input_summary"] = summary
            st.session_state["workspace_dir"] = str(workspace)
            st.session_state["generated_result"] = None
            st.success("Input loaded and validated successfully.")
        except Exception as exc:
            shutil.rmtree(workspace, ignore_errors=True)
            logging.exception("Streamlit input loading failed")
            st.error(f"Input processing failed. Trend analysis was not started.\n\n{exc}")
            st.stop()

    if st.session_state.get("loaded_signature") != signature:
        st.warning("Select **Load and validate input** to process this file.")
        st.stop()

    original = st.session_state["original_df"]
    data = st.session_state["trend_df"]
    summary = st.session_state["input_summary"]

    st.subheader("Input summary")
    col1, col2, col3, col4 = st.columns(4)
    col1.metric("Source records", f"{len(original):,}")
    col2.metric("Valid measurements", f"{len(data):,}")
    col3.metric("Carriers", f"{data['_carrier'].nunique():,}")
    col4.metric("Timestamp points", f"{data['_timestamp'].nunique():,}")

    st.write(f"**Mode:** {summary['source_mode']}")
    if summary["source_mode"] == "Full RTWP CSV pipeline":
        detail_cols = st.columns(3)
        detail_cols[0].metric(
            "RTWP source rows", f"{summary.get('rtwp_source_rows', 0):,}"
        )
        detail_cols[1].metric(
            "Processed RX carriers", f"{len(summary.get('processed_carriers', [])):,}"
        )
        detail_cols[2].metric(
            "PHYANT-only excluded", f"{len(summary.get('excluded_phyant_carriers', [])):,}"
        )
        excluded = summary.get("excluded_phyant_carriers", [])
        if excluded:
            st.caption("Excluded PHYANT-only carriers: " + ", ".join(map(str, excluded)))
    else:
        st.caption(f"Detected Excel header row: {summary.get('header_row')}")

    with st.expander("Preview source data", expanded=False):
        st.dataframe(original.head(100), use_container_width=True, hide_index=True)
        if len(original) > 100:
            st.caption("Showing the first 100 rows of the source data.")

    st.subheader("Trend analysis filters")
    available_carriers = sorted(data["_carrier"].dropna().astype(str).unique().tolist())
    minimum_time = data["_timestamp"].min()
    maximum_time = data["_timestamp"].max()
    st.caption(f"Available time range: {minimum_time} to {maximum_time}")

    with st.form("trend_analysis_form"):
        selected_carriers = st.multiselect(
            "Select one or more LNCEL/NRCELL carriers",
            options=available_carriers,
            default=[],
            help="Choose at least one carrier. Start typing to search the list.",
        )

        time_col1, time_col2 = st.columns(2)
        with time_col1:
            start_text = st.text_input(
                "Start time (optional)",
                placeholder="DD.MM.YYYY HH:MM:SS",
            )
        with time_col2:
            end_text = st.text_input(
                "End time (optional)",
                placeholder="DD.MM.YYYY HH:MM:SS",
            )

        selected_checkpoints = None
        if "_checkpoint" in data.columns:
            checkpoints = sorted(
                data["_checkpoint"].dropna().astype(str).unique().tolist()
            )
            if checkpoints:
                checkpoint_selection = st.multiselect(
                    "RIC checkpoints (leave empty for all)",
                    options=checkpoints,
                    default=[],
                )
                selected_checkpoints = checkpoint_selection or None
            else:
                st.caption("No populated RIC checkpoint labels were found.")
        else:
            st.caption("No RIC checkpoint column detected; checkpoint filtering is unavailable.")

        generate_clicked = st.form_submit_button(
            "Generate trend workbook",
            type="primary",
            use_container_width=True,
        )

    if generate_clicked:
        try:
            if not selected_carriers:
                raise ValueError("Select at least one carrier before generating the workbook.")

            start = _parse_optional_datetime(start_text, "Start time")
            end = _parse_optional_datetime(end_text, "End time")
            if start is not None and end is not None and start > end:
                raise ValueError("Start time cannot be after end time.")
            if start is not None and start > maximum_time:
                raise ValueError("Start time is outside the available data range.")
            if end is not None and end < minimum_time:
                raise ValueError("End time is outside the available data range.")

            filtered = core.apply_filters(
                data,
                selected_carriers,
                start,
                end,
                selected_checkpoints,
            )
            if filtered.empty:
                raise ValueError(
                    "No measurement records match the selected carriers, "
                    "time window and checkpoints."
                )

            workspace = Path(st.session_state["workspace_dir"])
            output_dir = workspace / f"run_{datetime.now():%Y%m%d_%H%M%S_%f}"
            output_dir.mkdir(parents=True, exist_ok=True)

            with st.spinner("Building pivot tables, charts and Excel workbook..."):
                workbook_path = core.write_output_workbook(
                    original=original,
                    filtered=filtered,
                    selected_carriers=selected_carriers,
                    checkpoints=selected_checkpoints,
                    start=start,
                    end=end,
                    output_directory=output_dir,
                )

            chart_paths = sorted(output_dir.glob("*.png"))
            workbook_bytes = workbook_path.read_bytes()
            bundle_bytes = _make_download_bundle(workbook_path, chart_paths)
            st.session_state["generated_result"] = {
                "workbook_name": workbook_path.name,
                "workbook_bytes": workbook_bytes,
                "bundle_name": f"{workbook_path.stem}_with_charts.zip",
                "bundle_bytes": bundle_bytes,
                "chart_paths": [str(path) for path in chart_paths],
                "selected_carriers": list(selected_carriers),
                "filtered_records": len(filtered),
                "time_start": str(filtered["_timestamp"].min()),
                "time_end": str(filtered["_timestamp"].max()),
                "checkpoints": selected_checkpoints,
            }
            st.success("Trend workbook generated successfully.")
        except Exception as exc:
            logging.exception("Streamlit trend generation failed")
            st.error(str(exc))

    result = st.session_state.get("generated_result")
    if result:
        st.divider()
        st.subheader("Generated output")

        result_cols = st.columns(3)
        result_cols[0].metric("Selected carriers", f"{len(result['selected_carriers']):,}")
        result_cols[1].metric("Filtered records", f"{result['filtered_records']:,}")
        result_cols[2].metric("PNG charts", f"{len(result['chart_paths']):,}")
        st.caption(
            f"Output time range: {result['time_start']} to {result['time_end']}"
        )

        download_col1, download_col2 = st.columns(2)
        with download_col1:
            st.download_button(
                "Download Excel workbook",
                data=result["workbook_bytes"],
                file_name=result["workbook_name"],
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                type="primary",
                use_container_width=True,
            )
        with download_col2:
            st.download_button(
                "Download workbook + PNG charts (ZIP)",
                data=result["bundle_bytes"],
                file_name=result["bundle_name"],
                mime="application/zip",
                use_container_width=True,
            )

        chart_paths = [Path(path) for path in result["chart_paths"]]
        if chart_paths:
            with st.expander("Preview generated PNG charts", expanded=True):
                for chart_path in chart_paths:
                    if chart_path.exists():
                        st.image(
                            str(chart_path),
                            caption=chart_path.stem,
                            use_container_width=True,
                        )


if __name__ == "__main__":
    main()
