import datetime
import json
import os
import subprocess
import sys
import tempfile
import unittest

import openpyxl


SCRIPT_PATH = os.path.join(os.path.dirname(__file__), "fill_actuals.py")
REPORT_DATE = datetime.date(2026, 6, 1)


class FillActualsStyleMatchingTests(unittest.TestCase):
    def run_processor(self, sheet_names, report_rows, unit1=False):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        workbook_path = os.path.join(temporary.name, "workbook.xlsx")
        report_path = os.path.join(temporary.name, "report.xlsx")
        output_path = os.path.join(temporary.name, "output.xlsx")

        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        for sheet_name in sheet_names:
            ws = workbook.create_sheet(title=sheet_name)
            ws.cell(row=4, column=3, value=REPORT_DATE)
            ws.cell(row=4, column=4, value=10)
        workbook.save(workbook_path)

        report = openpyxl.Workbook()
        ws_report = report.active
        ws_report.append(["DATE", "STYLE NO", "PRODUCTION"])
        for style, production in report_rows:
            ws_report.append([REPORT_DATE, style, production])
        report.save(report_path)

        command = [sys.executable, SCRIPT_PATH, workbook_path, report_path, output_path]
        if unit1:
            command.append("--unit1-season-suffix")
        result = subprocess.run(command, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True)
        self.assertEqual(result.returncode, 0, result.stderr)

        summary = json.loads(result.stdout.strip().splitlines()[-1])
        output = openpyxl.load_workbook(output_path, data_only=False)
        self.addCleanup(output.close)
        return output, summary

    def test_unit1_matches_style_only_worksheet_names(self):
        name = "S2754WTS071A"
        output, summary = self.run_processor([name], [(name, 12)], unit1=True)

        self.assertEqual(output.sheetnames, [name])
        self.assertEqual(output[name]["F4"].value, 12)
        self.assertEqual(output[name]["G4"].value, '=IF(ISNUMBER(F4),SUM($F$4:F4),"")')
        self.assertEqual(output[name]["F4"].alignment.horizontal, "center")
        self.assertEqual(summary["unmatchedStyles"], [])

    def test_unit1_matches_season_suffixed_worksheet_names(self):
        name = "F2725M900J-FW'27"
        output, summary = self.run_processor([name], [("F2725M900J", 23)], unit1=True)

        self.assertEqual(output.sheetnames, [name])
        self.assertEqual(output[name]["F4"].value, 23)
        self.assertEqual(summary["unmatchedStyles"], [])

    def test_unit1_matches_mixed_names_and_reports_unmatched_styles(self):
        names = ["S2754WTS071A", "S2725W900B-SS'27", "F2725M900J-FW'27"]
        rows = [
            ("S2754WTS071A", 10),
            ("S2725W900B", 20),
            ("F2725M900J", 30),
            ("UNKNOWNSTYLE", 99),
        ]
        output, summary = self.run_processor(names, rows, unit1=True)

        self.assertEqual(output.sheetnames, names)
        self.assertEqual([output[name]["F4"].value for name in names], [10, 20, 30])
        self.assertEqual(summary["unmatchedStyles"], ["UNKNOWNSTYLE"])

    def test_unit1_preserves_combined_jacket_pant_allocation(self):
        names = [
            "OJF27250009I-FW'27-Jacket",
            "OJF27250009I-FW'27-Pant",
            "COMBINEDSTYLE-Jacket",
            "COMBINEDSTYLE-Pant",
        ]
        rows = [("OJF27250009I", 9), ("COMBINEDSTYLE", 8)]
        output, summary = self.run_processor(names, rows, unit1=True)

        self.assertEqual(output.sheetnames, names)
        self.assertEqual([output[name]["F4"].value for name in names], [4, 5, 4, 4])
        self.assertEqual(
            summary["combinedSplitStyles"],
            ["COMBINEDSTYLE", "OJF27250009I-FW'27"],
        )

    def test_default_matching_remains_unchanged_for_unit23(self):
        names = ["U23STYLE", "U23SEASONSTYLE-SS'27"]
        output, summary = self.run_processor(
            names,
            [("U23STYLE", 11), ("U23SEASONSTYLE", 22)],
        )

        self.assertEqual(output.sheetnames, names)
        self.assertEqual(output["U23STYLE"]["F4"].value, 11)
        self.assertEqual(output["U23SEASONSTYLE-SS'27"]["F4"].value, 0)
        self.assertEqual(summary["unmatchedStyles"], ["U23SEASONSTYLE"])


if __name__ == "__main__":
    unittest.main()
