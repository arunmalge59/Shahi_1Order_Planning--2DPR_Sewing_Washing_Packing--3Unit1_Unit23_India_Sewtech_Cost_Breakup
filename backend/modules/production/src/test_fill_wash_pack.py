import json
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import date

import openpyxl

import fill_wash_pack


class Unit1StyleMatchingTests(unittest.TestCase):
    def test_supported_style_formats_and_season_variations(self):
        examples = [
            ("S2754WTS071A", "S2754WTS071A"),
            ("S2754WTS071A", "S2754WTS071ADENIMREGULARFIT"),
            ("S2754WTS071A-SS'27", "S2754WTS071A"),
            ("S2754WTS071A-SS'27", "S2754WTS071A-DENIMREGULARFIT-SS'27"),
            ("S2754WTS071A-DENIMREGULARFIT", "S2754WTS071A"),
        ]
        for sheet_name, dpr_style in examples:
            with self.subTest(sheet_name=sheet_name, dpr_style=dpr_style):
                self.assertEqual(
                    [sheet_name],
                    fill_wash_pack.unit1_style_sheets([sheet_name], dpr_style),
                )

        self.assertEqual(
            ["S2754WTS071A"],
            fill_wash_pack.unit1_style_sheets(
                ["S2754WTS071A"],
                " s2754wts071a - denim regular fit - fw'2031 ",
            ),
        )

    def test_complete_identifier_prevents_similar_prefix_match(self):
        self.assertEqual(
            [],
            fill_wash_pack.unit1_style_sheets(
                ["S2754WTS071A"],
                "S2754WTS071AB",
            ),
        )
        self.assertEqual(
            ["S2754WTS071AB"],
            fill_wash_pack.unit1_style_sheets(
                ["S2754WTS071A", "S2754WTS071AB"],
                "S2754WTS071ABDENIM",
            ),
        )

    def test_workbook_updates_items_dates_processes_and_reports_failures(self):
        target_items = [
            ("S2754WTS071A-SS'27", "AA01"),
            ("S2754WTS071A-ALT", "AA02"),
            ("S2725W900B", "AA03"),
            ("F2725M900J", "AA04"),
            ("OJF27250009I", "AA05"),
            ("S5555W111A-Jacket", "AA06"),
            ("S5555W111A-Pant", "AA07"),
        ]
        dpr_rows_by_date = {
            "2026-12-01": [
                ("S2754WTS071A", "AA01", 10, 20),
                ("S2754WTS071A", "AA02", 3, 4),
                ("S2725W900B-DENIM-SS'27", "AA03", 6, 8),
                ("S2754WTS071AB", "AA99", 30, 40),
            ],
            "2026-12-02": [
                ("F2725M900J-FW'27", "AA04", "invalid", 5),
                ("S2725W900B", "ZZ99", 9, 10),
            ],
            "2026-12-03": [
                ("S5555W111A-SET", None, 8, 10),
                ("OJF27250009I-DENIMREGULARFIT-SS'27", "AA05", 11, 12),
                ("S2725W900B", "AA03", 0, 0),
            ],
        }

        with tempfile.TemporaryDirectory() as workdir:
            target_path = os.path.join(workdir, "unit1_base.xlsx")
            report_path = os.path.join(workdir, "unit1_dpr.xlsx")
            output_path = os.path.join(workdir, "unit1_output.xlsx")
            self._create_target_workbook(target_path, target_items)
            self._create_dpr_workbook(report_path, dpr_rows_by_date)

            result = subprocess.run(
                [
                    sys.executable,
                    fill_wash_pack.__file__,
                    target_path,
                    report_path,
                    output_path,
                    "--unit1-style-matching",
                ],
                check=True,
                capture_output=True,
                text=True,
            )
            summary = json.loads(result.stdout.strip().splitlines()[-1])

            original = openpyxl.load_workbook(target_path, data_only=True)
            output = openpyxl.load_workbook(output_path, data_only=True)
            self.assertEqual(original.sheetnames, output.sheetnames)
            self.assertEqual(
                (10, 20),
                (output["S2754WTS071A-SS'27"]["K4"].value,
                 output["S2754WTS071A-SS'27"]["P4"].value),
            )
            self.assertEqual(
                (3, 4),
                (output["S2754WTS071A-ALT"]["K4"].value,
                 output["S2754WTS071A-ALT"]["P4"].value),
            )
            self.assertEqual(
                (6, 8),
                (output["S2725W900B"]["K4"].value, output["S2725W900B"]["P4"].value),
            )
            self.assertIsNone(output["F2725M900J"]["K5"].value)
            self.assertEqual(5, output["F2725M900J"]["P5"].value)
            self.assertIsNone(output["S2725W900B"]["K5"].value)
            self.assertEqual(
                (4, 5),
                (output["S5555W111A-Jacket"]["K6"].value,
                 output["S5555W111A-Jacket"]["P6"].value),
            )
            self.assertEqual(
                (4, 5),
                (output["S5555W111A-Pant"]["K6"].value,
                 output["S5555W111A-Pant"]["P6"].value),
            )
            self.assertEqual(
                (11, 12),
                (output["OJF27250009I"]["K6"].value,
                 output["OJF27250009I"]["P6"].value),
            )
            self.assertEqual(
                (0, 0),
                (output["S2725W900B"]["K6"].value, output["S2725W900B"]["P6"].value),
            )

            details = summary["unmatchedStyleDetails"]
            failures = {(item["style"], item["date"], item["process"]): item for item in details}
            self.assertIn(
                ("S2754WTS071AB", "2026-12-01", "Washing"),
                failures,
            )
            self.assertEqual(
                "Style not found in the base workbook.",
                failures[("S2754WTS071AB", "2026-12-01", "Washing")]["reason"],
            )
            self.assertEqual(
                "Item number not matched.",
                failures[("S2725W900B", "2026-12-02", "Packing")]["reason"],
            )
            self.assertEqual(
                "Invalid or missing quantity.",
                failures[("F2725M900J-FW'27", "2026-12-02", "Washing")]["reason"],
            )
            self.assertTrue(any(item["reason"] == "No DPR record found." for item in details))
            self.assertEqual(7, summary["unit1MatchingSummary"]["washingCellsUpdated"])
            self.assertEqual(8, summary["unit1MatchingSummary"]["packingCellsUpdated"])
            self.assertEqual(3, len(summary["dateWiseUpdateSummary"]))

    @staticmethod
    def _create_target_workbook(filepath, target_items):
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        dates = [date(2026, 12, day) for day in (1, 2, 3)]
        for sheet_name, item in target_items:
            worksheet = workbook.create_sheet(sheet_name)
            worksheet["B4"] = item
            for row, production_date in enumerate(dates, start=4):
                worksheet.cell(row=row, column=3, value=production_date)
        workbook.save(filepath)

    @staticmethod
    def _create_dpr_workbook(filepath, rows_by_date):
        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        for report_date, records in rows_by_date.items():
            worksheet = workbook.create_sheet(report_date)
            worksheet.cell(row=1, column=1, value="PO NO")
            worksheet.cell(row=1, column=2, value="STYLE NO")
            worksheet.cell(row=1, column=20, value="WASHING RECD")
            worksheet.cell(row=1, column=29, value="PACKING")
            worksheet.cell(row=2, column=21, value="ON DATE")
            worksheet.cell(row=2, column=30, value="ON DATE")
            for row_number, (style, item, washing, packing) in enumerate(records, start=3):
                worksheet.cell(row=row_number, column=1, value="PO-1")
                worksheet.cell(row=row_number, column=2, value=style)
                worksheet.cell(row=row_number, column=3, value=item)
                worksheet.cell(row=row_number, column=21, value=washing)
                worksheet.cell(row=row_number, column=30, value=packing)
        workbook.save(filepath)


if __name__ == "__main__":
    unittest.main()
