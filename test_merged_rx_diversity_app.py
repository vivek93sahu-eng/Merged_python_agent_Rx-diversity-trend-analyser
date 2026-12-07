"""Focused regression tests for the unified RTWP/trend pipeline.

Run with: python -m unittest -v test_merged_rx_diversity_app.py
"""
from __future__ import annotations

import tempfile
import unittest
from pathlib import Path
from io import StringIO

import pandas as pd

import merged_rx_diversity_app as app


class RTWPStageTests(unittest.TestCase):
    def test_section_filtering_phyant_exclusion_and_single_module_compaction(self):
        csv_text = """VSWR (dB)
not,an,rtwp,section
RTWP (dBm)
Radio module,Antenna/Port,RX carrier,01.12.2026 00:00:00,01.12.2026 00:15:00
RMOD-1,ANT1,LNCEL-10,-100,-98
RMOD-1,ANT3,LNCEL-10,-90,invalid
RMOD-2,PHYANT,LNCEL-20,-80,-81
RSSI (dBm)
Radio module,Antenna/Port,RX carrier,01.12.2026 00:00:00
RMOD-3,ANT1,LNCEL-30,-50
"""
        raw = app.read_input_csv(StringIO(csv_text))
        result = app.process_rtwp_data(raw)

        self.assertEqual(list(result.columns), app.RTWP_OUTPUT_COLUMNS)
        self.assertEqual(result["LNCEL Name"].unique().tolist(), ["LNCEL-10"])
        self.assertEqual(result.iloc[0]["RWTP Rx ant 1"], -100.0)
        # ANT3 is compacted to receive branch 2 for ANT1+ANT3 on one module.
        self.assertEqual(result.iloc[0]["RWTP Rx ant 2"], -90.0)
        self.assertEqual(result.iloc[0]["Rx diversity"], 10.0)
        self.assertTrue(pd.isna(result.iloc[1]["RWTP Rx ant 2"]))
        self.assertEqual(result.iloc[1]["Rx diversity"], 0.0)
        self.assertEqual(result.attrs["excluded_phyant_carriers"], ["LNCEL-20"])
        self.assertEqual(result.attrs["processed_carriers"], ["LNCEL-10"])

    def test_two_module_branch_mapping(self):
        csv_text = """RTWP (dBm)
Radio module,Antenna/Port,RX carrier,01.12.2026 00:00:00
RMOD-A,ANT1,NRCELL-7,-110
RMOD-A,ANT3,NRCELL-7,-105
RMOD-B,ANT1,NRCELL-7,-95
RMOD-B,ANT3,NRCELL-7,-90
"""
        result = app.process_rtwp_data(app.read_input_csv(StringIO(csv_text)))
        row = result.iloc[0]
        self.assertEqual(
            [row[f"RWTP Rx ant {i}"] for i in range(1, 5)],
            [-110.0, -105.0, -95.0, -90.0],
        )
        self.assertEqual(row["Rx diversity"], 20.0)

    def test_duplicate_antenna_source_key_is_rejected(self):
        csv_text = """RTWP (dBm)
Radio module,Antenna/Port,RX carrier,01.12.2026 00:00:00
RMOD-1,ANT1,LNCEL-1,-100
RMOD-1,ANT1,LNCEL-1,-101
"""
        with self.assertRaisesRegex(ValueError, "Duplicate antenna records"):
            app.process_rtwp_data(app.read_input_csv(StringIO(csv_text)))


class TrendStageTests(unittest.TestCase):
    def test_excel_formula_wrapped_timestamp_is_parsed(self):
        source = pd.DataFrame({
            "Period start time": ['="01.12.2026 00:00:00"'],
            "LNCEL Name": ["LNCEL-1"],
            "Rx diversity": [10],
        })

        _original, data, _mapping = app.load_input_dataframe(source)

        self.assertEqual(len(data), 1)
        self.assertEqual(
            data["_timestamp"].iloc[0],
            pd.Timestamp("2026-12-01 00:00:00"),
        )

    def test_alias_mapping_validation_and_duplicate_timestamp_mean(self):
        source = pd.DataFrame({
            "Period start time": [
                "01.12.2026 00:00:00",
                "01.12.2026 00:00:00",
                "bad timestamp",
            ],
            "LNCEL Name": ["LNCEL-1", "LNCEL-1", "LNCEL-1"],
            "RWTP Rx ant 1": [-100, -101, -99],
            "RWTP Rx ant 2": [-90, -91, -89],
            "RWTP Rx ant 3": [None, None, None],
            "RWTP Rx ant 4": [None, None, None],
            "Rx diversity": [10, 10, 12],
        })
        original, data, mapping = app.load_input_dataframe(source)
        self.assertEqual(mapping["timestamp"], "Period start time")
        self.assertEqual(mapping["carrier"], "LNCEL Name")
        self.assertEqual(mapping["antenna_1"], "RWTP Rx ant 1")
        self.assertEqual(len(data), 2)
        self.assertIn("_source_index", data.columns)

        pivot = app.build_pivot(data, "LNCEL-1")
        self.assertEqual(len(pivot), 1)
        self.assertAlmostEqual(float(pivot.iloc[0]["LNCEL-1"]), 10.0)
        self.assertAlmostEqual(float(pivot.iloc[0]["Grand Total"]), 10.0)

    def test_legacy_excel_header_detection_remains_available(self):
        with tempfile.TemporaryDirectory() as tmp_dir:
            path = Path(tmp_dir) / "legacy_input.xlsx"
            worksheet = pd.DataFrame([
                ["Generated report", None, None],
                ["Period start time", "LNCEL Name", "Rx diversity"],
                ["01.12.2026 00:00:00", "LNCEL-3", 7.5],
            ])
            with pd.ExcelWriter(path, engine="openpyxl") as writer:
                worksheet.to_excel(writer, sheet_name="Sheet1", index=False, header=False)

            original, data, mapping, loaded_path = app.load_input_file(path)
            self.assertEqual(loaded_path, path)
            self.assertEqual(mapping["timestamp"], "Period start time")
            self.assertEqual(len(original), 1)
            self.assertEqual(len(data), 1)
            self.assertEqual(float(data["_diversity"].iloc[0]), 7.5)

    def test_checkpoint_and_branch_inputs_remain_supported(self):
        source = pd.DataFrame({
            "Period start time": ["01.12.2026 00:00:00", "01.12.2026 00:00:00"],
            "LNCEL Name": ["LNCEL-2", "LNCEL-2"],
            "Rx diversity": [4, 6],
            "RIC checkpoint": ["CP-A", "CP-B"],
            "Rx branch": ["Branch 1", "Branch 2"],
        })
        _original, data, mapping = app.prepare_trend_dataframe(source)
        self.assertEqual(mapping["checkpoint"], "RIC checkpoint")
        self.assertEqual(mapping["branch"], "Rx branch")
        filtered = app.apply_filters(
            data, ["LNCEL-2"], None, None, ["CP-B"]
        )
        self.assertEqual(len(filtered), 1)
        pivot = app.build_pivot(filtered, "LNCEL-2")
        self.assertIn("Branch 2", pivot.columns)


class EndToEndTests(unittest.TestCase):
    def test_csv_result_flows_to_trend_and_final_workbook_without_intermediate_xlsx(self):
        csv_text = """RTWP (dBm)
Radio module,Antenna/Port,RX carrier,01.12.2026 00:00:00,01.12.2026 00:15:00
RMOD-1,ANT1,LNCEL-99,-100,-98
RMOD-1,ANT2,LNCEL-99,-90,-88
"""
        with tempfile.TemporaryDirectory() as tmp_dir:
            csv_path = Path(tmp_dir) / "report.csv"
            csv_path.write_text(csv_text, encoding="utf-8")

            # RTWP stage returns a DataFrame; stage 1 consumes that exact object.
            rtwp_result = app.run_rtwp_stage(csv_path)
            original, trend_data, _mapping = app.load_input_dataframe(rtwp_result)
            self.assertEqual(len(rtwp_result), 2)
            self.assertEqual(len(trend_data), 2)
            self.assertEqual(trend_data["_diversity"].tolist(), [10.0, 10.0])

            filtered = app.apply_filters(
                trend_data, ["LNCEL-99"], None, None, None
            )
            out_path = app.write_output_workbook(
                original=original,
                filtered=filtered,
                selected_carriers=["LNCEL-99"],
                checkpoints=None,
                start=None,
                end=None,
                output_directory=tmp_dir,
            )

            self.assertTrue(out_path.exists())
            self.assertTrue((Path(tmp_dir) / "LNCEL-99_Rx_Diversity_Trend.png").exists())
            self.assertEqual(
                sorted(p.suffix.lower() for p in Path(tmp_dir).iterdir()),
                [".csv", ".png", ".xlsx"],
            )
            # The workbook's Sheet1 is the RTWP processor's in-memory output.
            saved = pd.read_excel(out_path, sheet_name="Sheet1")
            self.assertEqual(saved.columns.tolist(), app.RTWP_OUTPUT_COLUMNS)
            self.assertEqual(saved["LNCEL Name"].iloc[0], "LNCEL-99")


if __name__ == "__main__":
    unittest.main(verbosity=2)
