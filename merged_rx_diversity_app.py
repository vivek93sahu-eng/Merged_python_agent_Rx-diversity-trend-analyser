
"""
UNIFIED RTWP PROCESSOR + RX DIVERSITY TREND ANALYZER
====================================================

Requirements:
    pandas
    numpy
    openpyxl
    xlsxwriter
    matplotlib

Install:
    pip install pandas numpy openpyxl xlsxwriter matplotlib

Run the complete CSV pipeline (RTWP CSV -> trend workbook):
    python merged_rx_diversity_app.py "network_element_report.csv"

Run the trend analyzer on an existing .xlsx/.xlsm workbook:
    python merged_rx_diversity_app.py "processed_rtwp.xlsx"

Optional output location:
    python merged_rx_diversity_app.py input.csv --output-dir ./results

When no input path is supplied, the application prompts for one.

Features:
    1. Automatically detects the Excel header row.
    2. Detects LNCEL/NRCELL carrier identifiers.
    3. Supports multiple carrier selections.
    4. Supports optional time-window filtering.
    5. Supports optional RIC checkpoint filtering.
    6. Detects an optional Rx branch column.
    7. Generates timestamp-based pivot tables.
    8. Generates matplotlib PNG trend charts.
    9. Generates native Excel line charts.
   10. Preserves the original source data in the output workbook.
   11. Logs invalid/skipped measurement rows.
   12. Supports repeated analyses without reloading the input.
   13. Connects the RTWP CSV processor to the trend analyzer in memory.
   14. Retains standalone Excel input for trend-only analyses.

Pipeline direction:
    RTWP CSV -> antenna mapping/diversity DataFrame -> trend analysis.
    The trend analyzer's pivot/chart workbook is not RTWP CSV input, so the
    compatible connection is the reverse of the order suggested by the
    original filenames/descriptions. No intermediate RTWP workbook is written.

Aggregation:
    Mean Rx diversity for duplicate timestamp/branch combinations.

When no Rx branch column exists:
    A single carrier-specific series is generated, matching
    the structure of the supplied reference output workbook.
"""

import argparse
import csv
import io
import logging
import math
import re
from collections import OrderedDict
from datetime import datetime
from pathlib import Path
from typing import Any, BinaryIO, Dict, List, Optional, Sequence, Tuple, Union

import numpy as np
import pandas as pd
import matplotlib

# The application is a CLI tool and must work on machines without a display.
matplotlib.use("Agg")
import matplotlib.pyplot as plt


# ============================================================
# RTWP CSV PROCESSING STAGE
# ============================================================

# The historical output spelling "RWTP" is intentional: it is part of the
# processor's supplied output contract and is recognized by the trend aliases.
RTWP_OUTPUT_COLUMNS = [
    "Period start time",
    "LNCEL Name",
    "RWTP Rx ant 1",
    "RWTP Rx ant 2",
    "RWTP Rx ant 3",
    "RWTP Rx ant 4",
    "Rx diversity",
]

VALID_ANTENNAS = {"ANT1", "ANT2", "ANT3", "ANT4"}
RTWP_SECTION_PATTERN = re.compile(r"^RTWP\s*(?:\(\s*)?DBM\s*\)?$", re.IGNORECASE)


def _text(value: Any) -> str:
    """Convert a cell value to stripped text without turning NaN into 'nan'."""
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass
    return str(value).strip()


def _unwrap_excel_formula_text(value: Any) -> Any:
    """Unwrap CSV-exported Excel formula strings such as ="01.12.2026 00:00:00"."""
    text = _text(value)
    match = re.fullmatch(r'=\s*"((?:[^"]|"")*)"', text)
    if match:
        return match.group(1).replace('""', '"')
    return value


def _normalise_header(value: Any) -> str:
    """Shared header normalization used by both source applications."""
    return re.sub(r"[^a-z0-9]+", "", _text(value).lower())


def validate_float(value: Any) -> Optional[float]:
    """Return a finite float, or None for blank, invalid, NaN, or infinite data."""
    raw = _text(value)
    if not raw:
        return None
    try:
        number = float(raw)
    except (TypeError, ValueError, OverflowError):
        return None
    return number if math.isfinite(number) else None


def read_input_csv(source: Union[str, Path, BinaryIO]) -> pd.DataFrame:
    """Read a sectioned CSV, padding shorter section rows to the widest row."""
    raw_data = (
        Path(source).read_bytes()
        if isinstance(source, (str, Path))
        else source.read()
    )
    if isinstance(raw_data, bytes):
        try:
            csv_text = raw_data.decode("utf-8-sig")
        except UnicodeDecodeError:
            # Some network-element exports are encoded as Windows-1252.
            csv_text = raw_data.decode("cp1252")
    else:
        csv_text = raw_data

    rows = list(csv.reader(io.StringIO(csv_text, newline="")))
    column_count = max((len(row) for row in rows), default=0)
    padded_rows = [row + [""] * (column_count - len(row)) for row in rows]
    return pd.DataFrame(padded_rows, dtype=str)


def _is_rtwp_section_title(row: Sequence[Any]) -> bool:
    nonempty = [_text(value) for value in row if _text(value)]
    return len(nonempty) == 1 and bool(RTWP_SECTION_PATTERN.fullmatch(nonempty[0]))


def _is_single_cell_section_title(row: Sequence[Any]) -> bool:
    nonempty = [_text(value) for value in row if _text(value)]
    if len(nonempty) != 1:
        return False
    title = nonempty[0]
    # A malformed row containing only a module/port/cell identifier is not a
    # report-section boundary.
    if title.upper().startswith(("RMOD", "RADIO MODULE", "ANT", "LNCEL", "NRCELL")):
        return False
    return True


def extract_rtwp_section(input_df: pd.DataFrame) -> Tuple[pd.DataFrame, List[str], int]:
    """Extract RTWP rows only; return normalized records, timestamps and header row."""
    if input_df is None or input_df.empty:
        raise ValueError("The input CSV is empty.")

    marker_indices = [
        idx for idx in range(len(input_df))
        if _is_rtwp_section_title(input_df.iloc[idx].tolist())
    ]
    if not marker_indices:
        raise ValueError("Could not find the 'RTWP (dBm)' section. Check the source report.")
    if len(marker_indices) > 1:
        raise ValueError("More than one 'RTWP (dBm)' section was found; the input is ambiguous.")

    section_title_idx = marker_indices[0]
    header_idx = None
    for row_idx in range(section_title_idx + 1, len(input_df)):
        row = input_df.iloc[row_idx].tolist()
        headers = {_normalise_header(value) for value in row}
        if {"radiomodule", "antennaport", "rxcarrier"}.issubset(headers):
            header_idx = row_idx
            break
        if _is_single_cell_section_title(row):
            break

    if header_idx is None:
        raise ValueError(
            "The RTWP section was found, but its header row is missing one or more "
            "required columns: Radio module, Antenna/Port, RX carrier."
        )

    raw_headers = [_text(value) for value in input_df.iloc[header_idx].tolist()]
    header_lookup = {
        _normalise_header(value): idx
        for idx, value in enumerate(raw_headers) if _text(value)
    }
    required_indices = {
        "Radio module": header_lookup["radiomodule"],
        "Antenna/Port": header_lookup["antennaport"],
        "RX carrier": header_lookup["rxcarrier"],
    }

    last_required_idx = max(required_indices.values())
    timestamp_indices = [
        idx for idx in range(last_required_idx + 1, len(raw_headers))
        if _text(raw_headers[idx])
    ]
    if not timestamp_indices:
        raise ValueError("No timestamp columns were found in the RTWP section.")

    section_end = len(input_df)
    for row_idx in range(header_idx + 1, len(input_df)):
        if _is_single_cell_section_title(input_df.iloc[row_idx].tolist()):
            section_end = row_idx
            break

    records = []
    for row_idx in range(header_idx + 1, section_end):
        row = input_df.iloc[row_idx].tolist()
        if not any(_text(value) for value in row):
            continue
        module_idx = required_indices["Radio module"]
        antenna_idx = required_indices["Antenna/Port"]
        carrier_idx = required_indices["RX carrier"]
        module = _text(row[module_idx]) if module_idx < len(row) else ""
        antenna = _text(row[antenna_idx]).upper() if antenna_idx < len(row) else ""
        carrier = _text(row[carrier_idx]) if carrier_idx < len(row) else ""

        if not carrier:
            raise ValueError(
                f"Malformed non-empty row {row_idx + 1} in RTWP section: RX carrier is blank."
            )
        if not module:
            raise ValueError(
                f"Malformed RTWP row {row_idx + 1}: Radio module is blank for {carrier!r}."
            )

        measurements = [
            _text(row[idx]) if idx < len(row) else ""
            for idx in timestamp_indices
        ]
        records.append({
            "_source_row": row_idx + 1,
            "Radio module": module,
            "Antenna/Port": antenna,
            "RX carrier": carrier,
            **{
                raw_headers[idx]: measurements[pos]
                for pos, idx in enumerate(timestamp_indices)
            },
        })

    if not records:
        raise ValueError("No data rows were found under the RTWP (dBm) section.")

    column_order = [
        "Radio module", "Antenna/Port", "RX carrier",
        *[raw_headers[idx] for idx in timestamp_indices], "_source_row",
    ]
    section_df = pd.DataFrame(records, columns=column_order)
    timestamp_columns = [raw_headers[idx] for idx in timestamp_indices]
    return section_df, timestamp_columns, header_idx + 1


def map_antenna_ports(carrier_rows: pd.DataFrame) -> Dict[Tuple[str, str], int]:
    """Map (radio module, antenna port) to zero-based receive branch indexes."""
    module_order = list(OrderedDict.fromkeys(carrier_rows["Radio module"].tolist()))
    module_ports = {
        module: set(carrier_rows.loc[
            carrier_rows["Radio module"] == module, "Antenna/Port"
        ].tolist())
        for module in module_order
    }

    if len(module_order) == 1:
        module = module_order[0]
        antenna_set = module_ports[module]
        if (
            len(antenna_set) == 2
            and "ANT1" in antenna_set
            and ("ANT2" in antenna_set or "ANT3" in antenna_set)
        ):
            second_antenna = "ANT2" if "ANT2" in antenna_set else "ANT3"
            return {(module, "ANT1"): 0, (module, second_antenna): 1}
        return {
            (module, "ANT1"): 0,
            (module, "ANT2"): 1,
            (module, "ANT3"): 2,
            (module, "ANT4"): 3,
        }

    if len(module_order) == 2:
        first_module, second_module = module_order
        return {
            (first_module, "ANT1"): 0,
            (first_module, "ANT3"): 1,
            (second_module, "ANT1"): 2,
            (second_module, "ANT3"): 3,
        }

    carrier = carrier_rows["RX carrier"].iloc[0]
    raise ValueError(
        f"RX carrier {carrier!r} has {len(module_order)} ANT-configured radio modules. "
        "The supplied rules define only one- and two-module configurations."
    )


def calculate_rx_diversity(antenna_values: Sequence[Any]) -> float:
    """Calculate max minus min among valid branch readings; empty set is 0.0."""
    valid_values = [
        value for value in (validate_float(item) for item in antenna_values)
        if value is not None
    ]
    if not valid_values:
        return 0.0
    return round(max(valid_values) - min(valid_values), 10)


def process_rtwp_data(input_df: pd.DataFrame) -> pd.DataFrame:
    """Convert a sectioned report DataFrame to the processor's seven-column result."""
    section_df, timestamp_columns, _header_row_1based = extract_rtwp_section(input_df)

    carrier_order = list(OrderedDict.fromkeys(section_df["RX carrier"].tolist()))
    ports_by_carrier = {
        carrier: set(section_df.loc[
            section_df["RX carrier"] == carrier, "Antenna/Port"
        ].tolist())
        for carrier in carrier_order
    }
    excluded_phyant_carriers = [
        carrier for carrier in carrier_order
        if "PHYANT" in ports_by_carrier[carrier]
        and not (ports_by_carrier[carrier] & VALID_ANTENNAS)
    ]

    eligible_rows = section_df[
        section_df["Antenna/Port"].isin(VALID_ANTENNAS)
    ].copy()
    if eligible_rows.empty:
        raise ValueError(
            "No ANT1..ANT4 records were found in the RTWP section. "
            "PHYANT-only carriers are intentionally excluded."
        )

    duplicate_mask = eligible_rows.duplicated(
        subset=["RX carrier", "Radio module", "Antenna/Port"], keep=False
    )
    if duplicate_mask.any():
        duplicates = eligible_rows.loc[
            duplicate_mask,
            ["RX carrier", "Radio module", "Antenna/Port", "_source_row"],
        ].to_dict("records")
        raise ValueError(
            "Duplicate antenna records found in the RTWP section for the same "
            f"carrier/module/port. Resolve these rows before processing: {duplicates[:10]}"
        )

    for timestamp in timestamp_columns:
        eligible_rows[timestamp] = eligible_rows[timestamp].map(validate_float)

    output_rows = []
    processed_carriers = []
    for carrier in carrier_order:
        if carrier in excluded_phyant_carriers:
            continue
        carrier_rows = eligible_rows[eligible_rows["RX carrier"] == carrier].copy()
        if carrier_rows.empty:
            continue

        port_map = map_antenna_ports(carrier_rows)
        processed_carriers.append(carrier)
        mapped_values = [[None, None, None, None] for _ in timestamp_columns]

        for _, source_row in carrier_rows.iterrows():
            source_key = (source_row["Radio module"], source_row["Antenna/Port"])
            output_branch = port_map.get(source_key)
            if output_branch is None:
                # The two-module rule defines only ANT1 and ANT3 per module.
                continue
            for time_idx, timestamp in enumerate(timestamp_columns):
                value = source_row[timestamp]
                if value is not None and not pd.isna(value):
                    mapped_values[time_idx][output_branch] = float(value)

        for time_idx, timestamp in enumerate(timestamp_columns):
            branches = mapped_values[time_idx]
            output_rows.append([
                timestamp,
                carrier,
                *branches,
                calculate_rx_diversity(branches),
            ])

    if not output_rows:
        raise ValueError("No ANT-configured RX carriers could be processed.")

    output_df = pd.DataFrame(output_rows, columns=RTWP_OUTPUT_COLUMNS)
    output_df.attrs["excluded_phyant_carriers"] = excluded_phyant_carriers
    output_df.attrs["processed_carriers"] = processed_carriers
    output_df.attrs["timestamp_columns"] = timestamp_columns
    output_df.attrs["rtwp_source_rows"] = int(len(section_df))
    return output_df


def run_rtwp_stage(source: Union[str, Path, BinaryIO]) -> pd.DataFrame:
    """Run CSV parsing and RTWP transformation; return in-memory trend input."""
    raw_df = read_input_csv(source)
    return process_rtwp_data(raw_df)


# ============================================================
# CONFIGURATION
# ============================================================

REQUIRED_COLUMNS = {
    "timestamp",
    "carrier",
    "diversity"
}

ANTENNA_COLUMNS = [
    "antenna_1",
    "antenna_2",
    "antenna_3",
    "antenna_4"
]

LOG_FILE = "rx_diversity_skipped_rows.log"
ACTIVE_LOG_FILE = LOG_FILE

DATE_FORMAT = "%d.%m.%Y %H:%M:%S"


# ============================================================
# LOGGING
# ============================================================

def configure_logging(log_file=LOG_FILE):
    """Configure logging for skipped rows and processing errors."""
    global ACTIVE_LOG_FILE
    ACTIVE_LOG_FILE = str(log_file)
    log_path = Path(log_file)
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logging.basicConfig(
        filename=str(log_path),
        level=logging.WARNING,
        format="%(asctime)s | %(levelname)s | %(message)s",
        force=True
    )


# ============================================================
# HEADER DETECTION AND COLUMN MAPPING
# ============================================================

def normalize_header(value):
    """Normalize a column heading using the shared cross-stage helper."""
    return _normalise_header(value)


def get_header_mapping():
    """Return recognized header aliases for measurement columns."""

    return {
        "timestamp": [
            "periodstarttime",
            "timestamp",
            "datetime",
            "measurementtime",
            "periodstart"
        ],

        "carrier": [
            "lncelname",
            "nrcellname",
            "cellname",
            "carriername",
            "rxcarrier",
            "carrier"
        ],

        "diversity": [
            "rxdiversity",
            "rxdiv",
            "diversity",
            "averagerxdiversity"
        ],

        "antenna_1": [
            "rwtprxant1",
            "rwtprxantenna1",
            "rxant1",
            "rxantenna1"
        ],

        "antenna_2": [
            "rwtprxant2",
            "rwtprxantenna2",
            "rxant2",
            "rxantenna2"
        ],

        "antenna_3": [
            "rwtprxant3",
            "rwtprxantenna3",
            "rxant3",
            "rxantenna3"
        ],

        "antenna_4": [
            "rwtprxant4",
            "rwtprxantenna4",
            "rxant4",
            "rxantenna4"
        ],

        "checkpoint": [
            "riccheckpoint",
            "riccheck",
            "checkpoint",
            "checkpointname",
            "riclabel"
        ],

        "branch": [
            "rxbranch",
            "rxbranchname",
            "branch",
            "branchname",
            "rxpath"
        ]
    }


def detect_header_row(file_path, sheet_name="Sheet1"):
    """
    Detect the actual header row by searching the first 50 rows.

    The timestamp, carrier and diversity columns must be identifiable.
    """

    preview = pd.read_excel(
        file_path,
        sheet_name=sheet_name,
        header=None,
        nrows=50
    )

    aliases = get_header_mapping()

    for row_number, row in preview.iterrows():

        normalized_values = {
            normalize_header(value)
            for value in row.tolist()
        }

        found = set()

        for canonical, possible_names in aliases.items():

            if any(name in normalized_values
                   for name in possible_names):

                found.add(canonical)

        if REQUIRED_COLUMNS.issubset(found):
            return int(row_number)

    raise ValueError(
        "Unable to detect the header row. "
        "Required columns: Period start time, LNCEL Name, Rx diversity."
    )


def map_columns(dataframe):
    """Map actual Excel column names to canonical internal names."""

    aliases = get_header_mapping()

    normalized_lookup = {}

    for column in dataframe.columns:

        normalized_lookup.setdefault(
            normalize_header(column),
            column
        )

    mapping = {}

    for canonical, possible_names in aliases.items():

        for alias in possible_names:

            if alias in normalized_lookup:

                mapping[canonical] = normalized_lookup[alias]
                break

    missing = REQUIRED_COLUMNS - set(mapping)

    if missing:
        raise ValueError(
            f"Missing mandatory columns: {sorted(missing)}"
        )

    return mapping


# ============================================================
# DATA LOADING AND VALIDATION
# ============================================================

def prepare_trend_dataframe(original, header_row=None):
    """Map and validate a source DataFrame without creating/re-reading an XLSX.

    ``original`` is retained unchanged (apart from dropping wholly blank rows)
    for the trend workbook's source sheet and carrier-specific source slices.
    This is the boundary that lets the RTWP processor feed the trend analyzer
    directly in memory.
    """
    if original is None or not isinstance(original, pd.DataFrame):
        raise TypeError("Trend input must be a pandas DataFrame.")

    original = original.dropna(how="all").copy()
    if original.empty:
        raise ValueError("The source worksheet contains no data.")

    mapping = map_columns(original)
    data = pd.DataFrame(index=original.index)
    data["_timestamp"] = pd.to_datetime(
        original[mapping["timestamp"]].map(_unwrap_excel_formula_text),
        dayfirst=True,
        errors="coerce",
    )
    data["_carrier"] = original[mapping["carrier"]].astype("string").str.strip()
    data["_diversity"] = pd.to_numeric(
        original[mapping["diversity"]], errors="coerce"
    )
    data["_source_index"] = original.index

    # Optional antenna measurements.
    for antenna in ANTENNA_COLUMNS:
        if antenna in mapping:
            data[antenna] = pd.to_numeric(original[mapping[antenna]], errors="coerce")

    checkpoint_column = mapping.get("checkpoint")
    if checkpoint_column:
        data["_checkpoint"] = (
            original[checkpoint_column].astype("string").str.strip()
        )

    branch_column = mapping.get("branch")
    if branch_column:
        data["_branch"] = original[branch_column].astype("string").str.strip()

    data = validate_measurements(data)
    if data.empty:
        raise ValueError("No valid measurement records remain after validation.")

    print("\nTrend input prepared successfully.")
    if header_row is not None:
        print(f"Detected header row: {header_row + 1}")
    print(f"Original source records: {len(original):,}")
    print(f"Valid measurement records: {len(data):,}")
    print(f"Time range: {data['_timestamp'].min()} to {data['_timestamp'].max()}")
    print(f"Available LNCEL/Rx carrier IDs: {data['_carrier'].nunique()}")
    print(
        f"Available checkpoints: {data['_checkpoint'].nunique()}"
        if "_checkpoint" in data.columns
        else "RIC checkpoint column: Not available"
    )
    if "_branch" in data.columns:
        print(f"Available Rx branches: {data['_branch'].nunique()}")
    else:
        print("Rx branch column: Not available")

    return original, data, mapping


def load_input_dataframe(frame):
    """Prepare an already-loaded DataFrame; does not write/read an intermediate file."""
    return prepare_trend_dataframe(frame)


def load_input_file(file_path):
    """Load the legacy Excel trend input and prepare validated measurements."""
    file_path = Path(file_path)
    if not file_path.exists():
        raise FileNotFoundError(f"Input file not found: {file_path}")
    if file_path.suffix.lower() not in [".xlsx", ".xlsm"]:
        raise ValueError("Please provide an Excel .xlsx or .xlsm file.")

    print("\nReading Excel workbook...")
    header_row = detect_header_row(file_path)
    original = pd.read_excel(
        file_path, sheet_name="Sheet1", header=header_row, dtype=object
    )
    original, data, mapping = prepare_trend_dataframe(
        original, header_row=header_row
    )
    return original, data, mapping, file_path


def validate_measurements(data):
    """
    Validate mandatory measurement fields.

    Invalid timestamps, missing carrier IDs and non-numeric diversity
    values are skipped and logged individually.

    Missing antenna readings are retained because antenna columns
    are not required to calculate the diversity trend.
    """

    valid_mask = (
        data["_timestamp"].notna()
        & data["_carrier"].notna()
        & data["_diversity"].notna()
        & data["_carrier"].astype(str).str.strip().ne("")
    )

    invalid_rows = data.loc[~valid_mask]

    for index, row in invalid_rows.iterrows():

        reasons = []

        if pd.isna(row["_timestamp"]):
            reasons.append("Invalid or missing timestamp")

        if (
            pd.isna(row["_carrier"])
            or not str(row["_carrier"]).strip()
        ):
            reasons.append("Missing carrier ID")

        if pd.isna(row["_diversity"]):
            reasons.append("Missing or non-numeric Rx diversity")

        logging.warning(
            "Skipped source row %s: %s",
            index,
            "; ".join(reasons)
        )

    if len(invalid_rows):

        print(
            f"WARNING: {len(invalid_rows)} invalid records skipped. "
            f"Details: {ACTIVE_LOG_FILE}"
        )

    valid = data.loc[valid_mask].copy()

    # Sort chronologically; repeated timestamps are allowed.
    valid = valid.sort_values("_timestamp")

    return valid


# ============================================================
# DISPLAY AND USER INPUT
# ============================================================

def extract_short_carrier_id(carrier):
    """Extract the leading LNCEL/NRCELL identifier for menu display."""

    match = re.match(
        r"^\s*((?:LNCEL|NRCELL)[-_]?\d+)",
        str(carrier),
        re.IGNORECASE
    )

    if match:
        return match.group(1)

    return str(carrier).split("(")[0].strip()


def display_carriers(data):
    """Display all available carriers as a numbered menu."""

    carriers = sorted(
        data["_carrier"].dropna().unique().tolist()
    )

    print("\n" + "=" * 75)
    print("AVAILABLE LNCEL / NRCELL CARRIERS")
    print("=" * 75)

    for number, carrier in enumerate(carriers, start=1):

        short_id = extract_short_carrier_id(carrier)

        print(
            f"{number:3}. {short_id:<15} | {carrier}"
        )

    print("=" * 75)

    return carriers


def select_carriers(data):
    """
    Ask the user to select one or more carriers.

    Supports comma-separated menu numbers, short carrier identifiers
    and full carrier names.
    """

    carriers = display_carriers(data)

    while True:

        answer = input(
            "\nSelect carrier number(s) or ID(s) "
            "(example: 1,2 or LNCEL-11,NRCELL-231): "
        ).strip()

        if not answer:
            print("Please select at least one carrier.")
            continue

        tokens = [
            item.strip()
            for item in re.split(r"[,;]", answer)
            if item.strip()
        ]

        selected = []
        errors = []

        for token in tokens:

            if token.isdigit():

                number = int(token)

                if 1 <= number <= len(carriers):
                    selected.append(carriers[number - 1])
                else:
                    errors.append(
                        f"Invalid menu number: {token}"
                    )

                continue

            matches = [
                carrier for carrier in carriers
                if (
                    carrier.lower() == token.lower()
                    or extract_short_carrier_id(carrier).lower()
                    == token.lower()
                )
            ]

            if len(matches) == 1:
                selected.extend(matches)

            elif len(matches) > 1:
                errors.append(
                    f"Ambiguous carrier ID: {token}"
                )

            else:
                errors.append(
                    f"Carrier not found: {token}"
                )

        if errors:

            for error in errors:
                print("ERROR:", error)

            print("Please enter the selections again.")
            continue

        selected = list(dict.fromkeys(selected))

        if selected:
            print("\nSelected carriers:")

            for carrier in selected:
                print(" -", carrier)

            return selected


def prompt_yes_no(message, default=True):
    """Prompt for a validated Yes/No response."""

    default_text = "Y/n" if default else "y/N"

    while True:

        answer = input(
            f"{message} ({default_text}): "
        ).strip().lower()

        if not answer:
            return default

        if answer in ["y", "yes"]:
            return True

        if answer in ["n", "no"]:
            return False

        print("Invalid response. Enter Y or N.")


def prompt_time_window(data):
    """
    Ask for optional start and end timestamps.

    Blank answers mean no boundary on that side.
    """

    minimum = data["_timestamp"].min()
    maximum = data["_timestamp"].max()

    print("\nAVAILABLE TIME RANGE")
    print("Start:", minimum)
    print("End:  ", maximum)

    while True:

        start_text = input(
            "\nEnter start time (DD.MM.YYYY HH:MM:SS) "
            "or press Enter for all: "
        ).strip()

        end_text = input(
            "Enter end time (DD.MM.YYYY HH:MM:SS) "
            "or press Enter for all: "
        ).strip()

        try:

            start = (
                pd.to_datetime(start_text, dayfirst=True)
                if start_text else None
            )

            end = (
                pd.to_datetime(end_text, dayfirst=True)
                if end_text else None
            )

            if start and end and start > end:
                print("Start time cannot be after end time.")
                continue

            if start and start > maximum:
                print("Start time is outside the available data range.")
                continue

            if end and end < minimum:
                print("End time is outside the available data range.")
                continue

            return start, end

        except (ValueError, TypeError):
            print(
                "Invalid date/time. "
                "Use DD.MM.YYYY HH:MM:SS."
            )


def prompt_checkpoints(data):
    """
    Ask for checkpoint selection if the source contains that column.

    Returns None when checkpoint filtering is not available or all
    checkpoints are requested.
    """

    if "_checkpoint" not in data.columns:

        print(
            "\nNo RIC checkpoint column detected. "
            "Checkpoint filtering will be skipped."
        )

        return None

    checkpoints = sorted(
        data["_checkpoint"]
        .dropna()
        .unique()
        .tolist()
    )

    if not checkpoints:
        print("No populated checkpoint labels available.")
        return None

    print("\nAVAILABLE RIC CHECKPOINTS")

    for number, checkpoint in enumerate(checkpoints, start=1):
        print(f"{number}. {checkpoint}")

    print("A. All checkpoints")

    while True:

        answer = input(
            "\nSelect checkpoint number(s), or A for all: "
        ).strip()

        if not answer or answer.upper() == "A":
            return None

        tokens = [
            item.strip()
            for item in re.split(r"[,;]", answer)
            if item.strip()
        ]

        selected = []
        invalid = False

        for token in tokens:

            if token.isdigit():

                number = int(token)

                if 1 <= number <= len(checkpoints):
                    selected.append(checkpoints[number - 1])
                else:
                    print("Invalid checkpoint number:", token)
                    invalid = True

            else:

                matches = [
                    cp for cp in checkpoints
                    if str(cp).lower() == token.lower()
                ]

                if matches:
                    selected.extend(matches)
                else:
                    print("Unknown checkpoint:", token)
                    invalid = True

        if not invalid and selected:
            return list(dict.fromkeys(selected))

        print("Please try again.")


# ============================================================
# FILTERING
# ============================================================

def apply_filters(data, carriers, start, end, checkpoints):
    """
    Filter measurements by carrier, time range and optional checkpoint.

    Returns a separate dataframe; the original loaded measurements
    remain unchanged for subsequent analyses.
    """

    filtered = data[
        data["_carrier"].isin(carriers)
    ].copy()

    if start is not None:
        filtered = filtered[
            filtered["_timestamp"] >= start
        ]

    if end is not None:
        filtered = filtered[
            filtered["_timestamp"] <= end
        ]

    if checkpoints is not None:

        if "_checkpoint" in filtered.columns:

            filtered = filtered[
                filtered["_checkpoint"].isin(checkpoints)
            ]

    return filtered


# ============================================================
# PIVOT GENERATION
# ============================================================

def build_pivot(carrier_data, carrier):
    """
    Build a timestamp-based pivot table.

    Aggregation:
        Mean Rx diversity for duplicate timestamp/branch combinations.

    If an Rx branch exists, each branch becomes a separate series.
    Otherwise, the carrier itself becomes the single series.
    """

    if "_branch" in carrier_data.columns:

        working = carrier_data.dropna(
            subset=["_branch"]
        ).copy()

        working["_branch"] = (
            working["_branch"].astype(str)
        )

        if working.empty:
            raise ValueError(
                f"No valid Rx branch labels for {carrier}."
            )

        pivot = working.pivot_table(
            index="_timestamp",
            columns="_branch",
            values="_diversity",
            aggfunc="mean"
        )

        pivot.columns.name = None

    else:

        pivot = carrier_data.pivot_table(
            index="_timestamp",
            values="_diversity",
            aggfunc="mean"
        )

        pivot.columns = [carrier]

    pivot = pivot.sort_index()

    pivot.index.name = "Period start time"

    pivot = pivot.replace(
        [np.inf, -np.inf],
        np.nan
    )

    pivot = pivot.dropna(how="all")

    if pivot.empty:
        raise ValueError(
            f"No pivot data available for {carrier}."
        )

    # Add a row-wise Grand Total (mean across available branches).
    pivot["Grand Total"] = pivot.mean(axis=1)

    return pivot


# ============================================================
# CHART GENERATION
# ============================================================

def safe_filename(value):
    """Convert a string into a filesystem-safe filename."""

    value = re.sub(
        r'[<>:"/\\|?*]',
        "_",
        str(value)
    )

    value = re.sub(r"\s+", "_", value)

    return value[:100]


def create_png_chart(
    pivot,
    carrier,
    checkpoint_label,
    output_directory
):
    """
    Generate and save a matplotlib Rx diversity trend chart.

    The Grand Total series is excluded from the chart to avoid
    duplicating the aggregate line when only one series exists.
    """

    fig, ax = plt.subplots(figsize=(14, 6))

    chart_columns = [
        column for column in pivot.columns
        if column != "Grand Total"
    ]

    plotted = 0

    for column in chart_columns:

        ax.plot(
            pivot.index,
            pivot[column],
            marker=".",
            markersize=3,
            linewidth=1.3,
            label=str(column)
        )

        plotted += 1

    if plotted == 0:
        plt.close(fig)
        raise ValueError("No chart series available.")

    title = (
        f"Rx Diversity Trend | {carrier}\n"
        f"RIC Checkpoint: {checkpoint_label}"
    )

    ax.set_title(title, fontsize=13)

    ax.set_xlabel("Period Start Time")
    ax.set_ylabel("Rx Diversity")

    ax.legend(
        loc="best",
        fontsize=8
    )

    ax.grid(
        True,
        linestyle="--",
        alpha=0.5
    )

    fig.autofmt_xdate()

    plt.tight_layout()

    filename = (
        f"{safe_filename(carrier)}_"
        f"Rx_Diversity_Trend.png"
    )

    chart_path = Path(output_directory) / filename

    fig.savefig(
        chart_path,
        dpi=150,
        bbox_inches="tight"
    )

    plt.close(fig)

    print("PNG chart saved:", chart_path)

    return chart_path


# ============================================================
# EXCEL WORKBOOK UTILITIES
# ============================================================

def make_sheet_name(carrier, existing_names):
    """
    Create a valid, unique Excel worksheet name.

    Excel limits worksheet names to 31 characters.
    """

    cleaned = re.sub(
        r"[\[\]:*?/\\]",
        "_",
        str(carrier)
    )

    base = "Pivot_" + cleaned

    base = base[:31]

    candidate = base
    counter = 1

    while candidate.lower() in {
        name.lower() for name in existing_names
    }:

        suffix = f"_{counter}"
        candidate = base[:31 - len(suffix)] + suffix
        counter += 1

    return candidate


def get_source_slice(original, carrier_data):
    """Retrieve the original unmodified source rows for a carrier."""

    source_indices = carrier_data["_source_index"].tolist()

    return original.loc[source_indices].copy()


def write_carrier_worksheet(
    writer,
    carrier,
    carrier_data,
    pivot,
    original,
    checkpoint_label,
    chart
):
    """
    Write one carrier's pivot, native Excel chart and source slice.

    The native Excel chart is created using XlsxWriter chart objects.
    The PNG chart is saved separately and is not used as an Excel chart.
    """

    workbook = writer.book

    existing = writer.sheets.keys()

    sheet_name = make_sheet_name(
        carrier,
        existing
    )

    worksheet = workbook.add_worksheet(sheet_name)

    writer.sheets[sheet_name] = worksheet

    # --------------------------------------------------------
    # Formats
    # --------------------------------------------------------

    title_format = workbook.add_format({
        "bold": True,
        "font_size": 14,
        "font_color": "white",
        "bg_color": "#17365D",
        "align": "left",
        "valign": "vcenter"
    })

    header_format = workbook.add_format({
        "bold": True,
        "font_color": "white",
        "bg_color": "#4472C4",
        "border": 1,
        "text_wrap": True
    })

    total_format = workbook.add_format({
        "bold": True,
        "bg_color": "#D9EAF7",
        "num_format": "0.00"
    })

    datetime_format = workbook.add_format({
        "num_format": "dd.mm.yyyy hh:mm:ss"
    })

    section_format = workbook.add_format({
        "bold": True,
        "font_size": 12,
        "font_color": "white",
        "bg_color": "#548235"
    })

    # --------------------------------------------------------
    # Pivot title
    # --------------------------------------------------------

    worksheet.merge_range(
        "A1:H1",
        f"Rx Diversity Trend - {carrier}",
        title_format
    )

    worksheet.write(
        "A2",
        f"RIC Checkpoint(s): {checkpoint_label}"
    )

    # --------------------------------------------------------
    # Pivot table
    # --------------------------------------------------------

    pivot_export = pivot.copy()

    pivot_export.index = pd.to_datetime(
        pivot_export.index
    )

    pivot_export.to_excel(
        writer,
        sheet_name=sheet_name,
        startrow=3,
        startcol=0,
        index=True
    )

    # Format pivot header.
    for col_num, column_name in enumerate(
        ["Period start time"] + list(pivot_export.columns)
    ):

        worksheet.write(
            3,
            col_num,
            column_name,
            header_format
        )

    number_of_records = len(pivot_export)

    number_of_columns = len(pivot_export.columns)

    first_data_row = 4
    last_data_row = first_data_row + number_of_records - 1

    # Grand Total row.
    grand_total_row = last_data_row + 1

    worksheet.write(
        grand_total_row,
        0,
        "Grand Total",
        header_format
    )

    for col_num in range(number_of_columns):

        column_name = pivot_export.columns[col_num]

        if column_name == "Grand Total":
            value = pivot_export[column_name].mean()
        else:
            value = pivot_export[column_name].mean()

        worksheet.write_number(
            grand_total_row,
            col_num + 1,
            float(value),
            total_format
        )

    # Apply date formatting.
    worksheet.set_column(
        0,
        0,
        21,
        datetime_format
    )

    worksheet.set_column(
        1,
        number_of_columns,
        18
    )

    worksheet.freeze_panes(4, 1)

    worksheet.autofilter(
        3,
        0,
        last_data_row,
        number_of_columns
    )

    # --------------------------------------------------------
    # Native Excel line chart
    # --------------------------------------------------------

    excel_chart = workbook.add_chart({
        "type": "line"
    })

    chart_columns = [
        column
        for column in pivot_export.columns
        if column != "Grand Total"
    ]

    for series_number, column_name in enumerate(chart_columns):

        excel_chart.add_series({

            "name": [
                sheet_name,
                3,
                series_number + 1
            ],

            "categories": [
                sheet_name,
                first_data_row,
                0,
                last_data_row,
                0
            ],

            "values": [
                sheet_name,
                first_data_row,
                series_number + 1,
                last_data_row,
                series_number + 1
            ],

            "marker": {
                "type": "circle",
                "size": 3
            },

            "line": {
                "width": 1.5
            }
        })

    excel_chart.set_title({
        "name": (
            f"Rx Diversity | {extract_short_carrier_id(carrier)}"
            f" | {checkpoint_label}"
        )
    })

    excel_chart.set_x_axis({
        "name": "Period Start Time",
        "date_axis": True,
        "num_format": "hh:mm:ss",
        "label_position": "low"
    })

    excel_chart.set_y_axis({
        "name": "Rx Diversity",
        "major_gridlines": {
            "visible": True
        }
    })

    excel_chart.set_legend({
        "position": "bottom"
    })

    excel_chart.set_size({
        "width": 900,
        "height": 450
    })

    worksheet.insert_chart(
        "E3",
        excel_chart
    )

    # --------------------------------------------------------
    # Source data slice
    # --------------------------------------------------------

    source_slice = get_source_slice(
        original,
        carrier_data
    )

    source_start_row = grand_total_row + 5

    worksheet.merge_range(
        source_start_row,
        0,
        source_start_row,
        min(len(source_slice.columns) - 1, 7),
        f"SOURCE DATA SLICE - {carrier}",
        section_format
    )

    source_slice.to_excel(
        writer,
        sheet_name=sheet_name,
        startrow=source_start_row + 1,
        startcol=0,
        index=False,
        header=True
    )

    source_header_row = source_start_row + 1

    for col_num, column_name in enumerate(source_slice.columns):

        worksheet.write(
            source_header_row,
            col_num,
            column_name,
            header_format
        )

    worksheet.set_column(
        0,
        len(source_slice.columns) - 1,
        20
    )

    return sheet_name


# ============================================================
# EXCEL OUTPUT GENERATION
# ============================================================

def write_output_workbook(
    original,
    filtered,
    selected_carriers,
    checkpoints,
    start,
    end,
    output_directory
):
    """
    Generate the final Excel workbook.

    Sheet1:
        Original source data, unfiltered and unmodified.

    Pivot_<carrier>:
        Carrier-specific pivot table.
        Grand Total column and row.
        Native Excel line chart.
        Original source data slice.
    """

    timestamp = datetime.now().strftime(
        "%Y%m%d_%H%M%S"
    )

    output_path = (
        Path(output_directory)
        / f"Rx_Diversity_Trend_{timestamp}.xlsx"
    )

    checkpoint_label = (
        ", ".join(map(str, checkpoints))
        if checkpoints
        else "All checkpoints"
    )

    with pd.ExcelWriter(
        output_path,
        engine="xlsxwriter",
        datetime_format=DATE_FORMAT
    ) as writer:

        workbook = writer.book

        # ----------------------------------------------------
        # Original source sheet
        # ----------------------------------------------------

        original.to_excel(
            writer,
            sheet_name="Sheet1",
            index=False
        )

        source_ws = writer.sheets["Sheet1"]

        source_ws.freeze_panes(1, 0)
        source_ws.autofilter(
            0,
            0,
            len(original),
            len(original.columns) - 1
        )

        source_header_format = workbook.add_format({
            "bold": True,
            "font_color": "white",
            "bg_color": "#4472C4",
            "text_wrap": True
        })

        for col_num, column_name in enumerate(original.columns):

            source_ws.write(
                0,
                col_num,
                column_name,
                source_header_format
            )

            source_ws.set_column(
                col_num,
                col_num,
                20
            )

        # ----------------------------------------------------
        # One worksheet per selected carrier
        # ----------------------------------------------------

        for carrier in selected_carriers:

            carrier_data = filtered[
                filtered["_carrier"] == carrier
            ].copy()

            if carrier_data.empty:
                print(
                    f"Skipping {carrier}: no records in selection."
                )
                continue

            pivot = build_pivot(
                carrier_data,
                carrier
            )

            png_path = create_png_chart(
                pivot,
                carrier,
                checkpoint_label,
                output_directory
            )

            sheet_name = write_carrier_worksheet(
                writer=writer,
                carrier=carrier,
                carrier_data=carrier_data,
                pivot=pivot,
                original=original,
                checkpoint_label=checkpoint_label,
                chart=png_path
            )

            print(
                f"Excel worksheet created: {sheet_name}"
            )

    print("\n" + "=" * 65)
    print("EXCEL OUTPUT GENERATED SUCCESSFULLY")
    print("=" * 65)

    print("Workbook:", output_path.resolve())

    return output_path


# ============================================================
# ANALYSIS WORKFLOW
# ============================================================

def run_analysis(
    original,
    data,
    output_directory
):
    """Execute one interactive carrier trend analysis."""

    print("\n" + "=" * 75)
    print("RX DIVERSITY TREND ANALYSIS")
    print("=" * 75)

    selected_carriers = select_carriers(data)

    start, end = prompt_time_window(data)

    checkpoints = prompt_checkpoints(data)

    filtered = apply_filters(
        data,
        selected_carriers,
        start,
        end,
        checkpoints
    )

    if filtered.empty:

        print(
            "\nNo measurement records match the selected "
            "carriers, time window and checkpoints."
        )

        return False

    print("\nFILTER SUMMARY")
    print("-" * 60)

    print("Selected carriers:", len(selected_carriers))
    print("Filtered records:", len(filtered))

    print("Time range:")
    print(filtered["_timestamp"].min())
    print("to")
    print(filtered["_timestamp"].max())

    print("Checkpoint filter:", checkpoints or "All")

    print("-" * 60)

    output_path = write_output_workbook(
        original=original,
        filtered=filtered,
        selected_carriers=selected_carriers,
        checkpoints=checkpoints,
        start=start,
        end=end,
        output_directory=output_directory
    )

    print("\nAnalysis completed.")
    print("Output workbook:", output_path.resolve())

    return True


# ============================================================
# MAIN
# ============================================================

def build_argument_parser():
    """Create the unified command-line interface."""
    parser = argparse.ArgumentParser(
        description=(
            "Process a sectioned RTWP CSV in memory and generate Rx diversity "
            "trend workbooks, or analyze an existing .xlsx/.xlsm workbook."
        )
    )
    parser.add_argument(
        "input_file", nargs="?",
        help="Sectioned RTWP .csv or existing trend-input .xlsx/.xlsm file",
    )
    parser.add_argument(
        "--output-dir", type=Path, default=None,
        help="Directory for the final trend workbook and PNG charts (default: input directory)",
    )
    parser.add_argument(
        "--log-file", default=LOG_FILE,
        help=f"Warning/error log path (default: {LOG_FILE})",
    )
    return parser


def main(argv=None):
    """Run RTWP CSV -> in-memory trend analysis, or standalone Excel analysis."""
    parser = build_argument_parser()
    args = parser.parse_args(argv)
    configure_logging(args.log_file)

    print("\n" + "=" * 75)
    print("       TELECOM RX DIVERSITY - UNIFIED PROCESSOR")
    print("=" * 75)

    file_path = args.input_file
    if not file_path:
        file_path = input("\nEnter the input CSV/XLSX/XLSM file path: ").strip().strip('"')
    if not file_path:
        parser.error("No input file specified.")

    input_path = Path(file_path)
    suffix = input_path.suffix.lower()
    try:
        if suffix == ".csv":
            print("\nReading sectioned RTWP CSV and processing antenna branches...")
            # Stage boundary: this DataFrame is passed straight to trend analysis.
            rtwp_result = run_rtwp_stage(input_path)
            print(f"RTWP records produced: {len(rtwp_result):,}")
            print(
                "Processed RX carriers: "
                f"{len(rtwp_result.attrs.get('processed_carriers', [])):,}"
            )
            print(
                "Timestamps per carrier: "
                f"{len(rtwp_result.attrs.get('timestamp_columns', [])):,}"
            )
            excluded = rtwp_result.attrs.get("excluded_phyant_carriers", [])
            print(f"PHYANT-only carriers excluded: {len(excluded):,}")
            if excluded:
                print("Excluded carriers: " + ", ".join(excluded))
            original, data, mapping = load_input_dataframe(rtwp_result)
        elif suffix in {".xlsx", ".xlsm"}:
            # Backward-compatible standalone trend-analysis input mode.
            original, data, mapping, input_path = load_input_file(input_path)
        else:
            raise ValueError(
                "Unsupported input format. Provide a sectioned .csv, .xlsx or .xlsm file."
            )
    except KeyboardInterrupt:
        print("\nOperation interrupted by user.")
        return 130
    except Exception as error:
        print("\nERROR LOADING/PROCESSING INPUT:")
        print(error)
        logging.exception("Initial input processing failed; trend analysis was not started")
        return 1

    output_directory = args.output_dir or input_path.parent
    output_directory = Path(output_directory)
    try:
        output_directory.mkdir(parents=True, exist_ok=True)
    except OSError as error:
        print(f"\nERROR creating output directory: {error}")
        logging.exception("Output directory creation failed")
        return 1

    # Repeated analyses reuse the same validated data, as in the original app.
    while True:
        try:
            run_analysis(
                original=original,
                data=data,
                output_directory=output_directory,
            )
        except KeyboardInterrupt:
            print("\nOperation interrupted by user.")
            break
        except Exception as error:
            print("\nERROR DURING ANALYSIS:")
            print(error)
            logging.exception("Analysis failed")

        print("\n" + "=" * 75)
        if not prompt_yes_no("Would you like to run another analysis?", default=False):
            print("\nExiting unified Rx Diversity processor.")
            break
        print("\nThe original source data remains loaded. No file reload is required.")

    return 0


if __name__ == "__main__":
    raise SystemExit(main())
