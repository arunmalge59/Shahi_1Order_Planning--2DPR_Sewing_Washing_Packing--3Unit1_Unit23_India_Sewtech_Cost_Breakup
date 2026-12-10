import datetime
import json
import os
import subprocess
import sys

import openpyxl
import pytest


ROOT = os.path.dirname(__file__)
SEWING_SCRIPT = os.path.join(ROOT, "fill_unit23_sewing.py")
DPR_SCRIPT = os.path.join(ROOT, "fill_unit23_item_reports.py")
DATE_4 = datetime.date(2026, 12, 4)
DATE_5 = datetime.date(2026, 12, 5)


def create_workbook(path, sheet_rows):
    workbook = openpyxl.Workbook()
    workbook.remove(workbook.active)
    for sheet_name, item, dates in sheet_rows:
        worksheet = workbook.create_sheet(sheet_name)
        worksheet.append([])
        worksheet.append([])
        worksheet.append(["Style", "Item No.", "Date"])
        for date_value in dates:
            row_number = worksheet.max_row + 1
            worksheet.cell(row=row_number, column=1, value="unrelated style")
            worksheet.cell(row=row_number, column=2, value=item)
            worksheet.cell(row=row_number, column=3, value=date_value)
            worksheet.cell(row=row_number, column=6, value=71)
            worksheet.cell(row=row_number, column=11, value=72)
            worksheet.cell(row=row_number, column=16, value=73)
    workbook.save(path)


def create_sewing_report(path, rows, header=None):
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.append(header or ["DATE", "STYLE NO", "ITEM#", "PRODUCTION"])
    for row in rows:
        worksheet.append(row)
    workbook.save(path)


def create_dpr(path, rows, header=None):
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.append(header or ["ITEM", "REPORTED QTY", "PRODUCED QTY", "BUYER"])
    for row in rows:
        worksheet.append(row)
    workbook.save(path)


def run_script(script, *args):
    result = subprocess.run(
        [sys.executable, script, *map(str, args)],
        capture_output=True,
        text=True,
    )
    assert result.returncode == 0, result.stderr
    return json.loads(result.stdout.strip().splitlines()[-1])


def read_book(path):
    return openpyxl.load_workbook(path, data_only=True)


def row_for_date(worksheet, item, date_value):
    for row_number in range(4, worksheet.max_row + 1):
        if worksheet.cell(row_number, 2).value == item:
            cell_date = worksheet.cell(row_number, 3).value
            if isinstance(cell_date, datetime.datetime):
                cell_date = cell_date.date()
            if cell_date == date_value:
                return row_number
    raise AssertionError("No row for {} on {}".format(item, date_value))


def test_sewing_matches_only_normalized_item_sums_and_zero_fills(tmp_path):
    workbook_path = tmp_path / "workbook.xlsx"
    report_path = tmp_path / "sewing.xlsx"
    output_path = tmp_path / "output.xlsx"
    create_workbook(workbook_path, [
        ("destination-one", "AA 01", [DATE_4, DATE_5]),
        ("destination-two", "BB02", [DATE_4, DATE_5]),
    ])
    create_sewing_report(report_path, [
        ["05-Dec-2026", "STYLE DOES NOT MATCH", " aa\u00a001 ", 100],
        ["05-Dec-2026", "ANOTHER STYLE", "AA01", 25],
        ["05-Dec-2026", "UNKNOWN STYLE", "BB02", 0],
        ["05-Dec-2026", "NO SHEET", "CC03", 9],
        ["05-Dec-2026", "SUMMARY", None, 1000],
        [None, None, None, None],
    ])

    summary = run_script(SEWING_SCRIPT, workbook_path, report_path, output_path)
    workbook = read_book(output_path)
    one = workbook["destination-one"]
    two = workbook["destination-two"]

    assert one.cell(row_for_date(one, "AA 01", DATE_5), 6).value == 125
    assert two.cell(row_for_date(two, "BB02", DATE_5), 6).value == 0
    assert one["F4"].value == 71
    assert one["K5"].value == 72
    assert one["P5"].value == 73
    assert {record["reason"] for record in summary["unwrittenRecords"]} == {
        "No sheet for this item",
        "Skipped total/blank row",
    }


@pytest.mark.parametrize("item_header", ["ITEM", "ITEM NO", "ITEM NO."])
def test_sewing_accepts_supported_item_headers(tmp_path, item_header):
    workbook_path = tmp_path / "workbook.xlsx"
    report_path = tmp_path / "sewing.xlsx"
    output_path = tmp_path / "output.xlsx"
    create_workbook(workbook_path, [("one", "AA01", [DATE_4])])
    create_sewing_report(
        report_path,
        [["04-Dec-2026", "irrelevant", "AA01", 11]],
        header=["DATE", "STYLE NO", item_header, "PRODUCTION"],
    )

    run_script(SEWING_SCRIPT, workbook_path, report_path, output_path)
    workbook = read_book(output_path)
    assert workbook["one"]["F4"].value == 11


def test_wash_same_report_is_idempotent_and_only_reported_qty_is_used(tmp_path):
    workbook_path = tmp_path / "workbook.xlsx"
    report_path = tmp_path / "wash.xlsx"
    first_output = tmp_path / "first.xlsx"
    second_output = tmp_path / "second.xlsx"
    create_workbook(workbook_path, [
        ("one", "AA01", [DATE_4, DATE_5]),
        ("two", "BB02", [DATE_4, DATE_5]),
    ])
    create_dpr(report_path, [
        ["aa 01", 4, 400, "Adidas"],
        ["AA01", 6, 600, "Adidas"],
    ])

    run_script(DPR_SCRIPT, workbook_path, report_path, first_output, "washing", "2026-12-04")
    run_script(DPR_SCRIPT, first_output, report_path, second_output, "washing", "2026-12-04")
    workbook = read_book(second_output)
    assert workbook["one"]["K4"].value == 10
    assert workbook["two"]["K4"].value == 0
    assert workbook["one"]["K5"].value == 72
    assert workbook["one"]["F4"].value == 71
    assert workbook["one"]["P4"].value == 73


def test_later_same_date_report_replaces_and_zeroes_omitted_items(tmp_path):
    workbook_path = tmp_path / "workbook.xlsx"
    first_report = tmp_path / "first.xlsx"
    second_report = tmp_path / "second.xlsx"
    first_output = tmp_path / "first_output.xlsx"
    second_output = tmp_path / "second_output.xlsx"
    create_workbook(workbook_path, [
        ("one", "AA01", [DATE_4]),
        ("two", "BB02", [DATE_4]),
    ])
    create_dpr(first_report, [["AA01", 100, 900, "Adidas"], ["BB02", 200, 800, "Adidas"]])
    create_dpr(second_report, [["AA01", 7, 700, "Adidas"]])

    run_script(DPR_SCRIPT, workbook_path, first_report, first_output, "washing", "2026-12-04")
    run_script(DPR_SCRIPT, first_output, second_report, second_output, "washing", "2026-12-04")
    workbook = read_book(second_output)
    assert workbook["one"]["K4"].value == 7
    assert workbook["two"]["K4"].value == 0


def test_pack_writes_reported_qty_and_reports_all_unwritten_reasons(tmp_path):
    workbook_path = tmp_path / "workbook.xlsx"
    report_path = tmp_path / "pack.xlsx"
    output_path = tmp_path / "output.xlsx"
    create_workbook(workbook_path, [
        ("ambiguous-one", "AA01", [DATE_4]),
        ("ambiguous-two", "AA01", [DATE_4]),
        ("missing-date", "BB02", [DATE_5]),
        ("valid", "CC03", [DATE_4]),
        ("pack-valid", "EE05", [DATE_4]),
    ])
    create_dpr(report_path, [
        ["AA01", 10, 100, "Adidas"],
        ["BB02", 12, 120, "Adidas"],
        ["DD04", 5, 50, "H&M"],
        ["CC03", "invalid", 60, "Adidas"],
        ["EE05", 8, 800, "Adidas"],
        ["TOTAL", 27, 330, ""],
        [None, None, None, None],
    ], header=["ITEM", "REPORTED QTY", "PRODUCED QTY", "BUYER"])

    summary = run_script(DPR_SCRIPT, workbook_path, report_path, output_path, "packing", "2026-12-04")
    workbook = read_book(output_path)
    assert workbook["ambiguous-one"]["P4"].value == 73
    assert workbook["ambiguous-two"]["P4"].value == 73
    assert workbook["valid"]["P4"].value == 0
    assert workbook["valid"]["K4"].value == 72
    assert workbook["valid"]["F4"].value == 71
    assert workbook["pack-valid"]["P4"].value == 8
    assert workbook["pack-valid"]["K4"].value == 72
    assert {record["reason"] for record in summary["unwrittenRecords"]} == {
        "Ambiguous item",
        "Date row not found",
        "No sheet for this item",
        "Invalid quantity",
        "Skipped total/blank row",
    }
    missing_date = next(
        record for record in summary["unwrittenRecords"]
        if record["reason"] == "Date row not found"
    )
    assert missing_date["itemColumnMissing"] is False


def test_destination_date_row_with_item_missing_in_column_b_is_reported(tmp_path):
    workbook_path = tmp_path / "workbook.xlsx"
    report_path = tmp_path / "wash.xlsx"
    output_path = tmp_path / "output.xlsx"
    create_workbook(workbook_path, [("one", "AA01", [DATE_4])])
    workbook = openpyxl.load_workbook(workbook_path)
    worksheet = workbook["one"]
    worksheet["B4"] = None
    workbook.save(workbook_path)
    create_dpr(report_path, [["AA01", 5, 500, "Adidas"]])

    summary = run_script(DPR_SCRIPT, workbook_path, report_path, output_path, "washing", "2026-12-04")
    record = summary["unwrittenRecords"][0]
    assert record["reason"] == "No sheet for this item"
    assert record["itemColumnMissing"] is True
    assert record["detail"]


def test_real_december_workbooks_match_manual_actuals_when_configured(tmp_path):
    data_dir = os.environ.get("UNIT23_TEST_DATA_DIR")
    base_path = os.environ.get("UNIT23_BASE_WORKBOOK")
    manual_path = os.environ.get("UNIT23_MANUAL_WORKBOOK")
    if not data_dir or not base_path or not manual_path:
        pytest.skip(
            "Set UNIT23_TEST_DATA_DIR, UNIT23_BASE_WORKBOOK, and UNIT23_MANUAL_WORKBOOK "
            "to run the real-workbook comparison."
        )

    names = [
        "4____5__sewing_line_plan.xlsx",
        "Dec_4_wash.xlsx",
        "dec_5_wash.xlsx",
        "dec_4_pack.xlsx",
        "dec_5_pack.xlsx",
    ]
    paths = [os.path.join(data_dir, name) for name in names]
    missing = [path for path in [base_path, manual_path, *paths] if not os.path.isfile(path)]
    if missing:
        pytest.skip("Missing real-workbook comparison input(s): {}".format(", ".join(missing)))

    current = str(tmp_path / "sewing.xlsx")
    run_script(SEWING_SCRIPT, base_path, paths[0], current)
    for index, (process, date_text) in enumerate((
        ("washing", "2026-12-04"),
        ("washing", "2026-12-05"),
        ("packing", "2026-12-04"),
        ("packing", "2026-12-05"),
    ), start=1):
        output = str(tmp_path / "dpr_{}.xlsx".format(index))
        run_script(DPR_SCRIPT, current, paths[index], output, process, date_text)
        current = output

    actual = read_book(current)
    manual = read_book(manual_path)
    assert len(actual.sheetnames) == len(manual.sheetnames) == 39
    assert actual.sheetnames == manual.sheetnames

    def item_value(item, target_date, column):
        matching_values = []
        normalized = "".join(str(item).replace("\u00a0", " ").split()).upper()
        for sheet_name in actual.sheetnames:
            for row in range(4, actual[sheet_name].max_row + 1):
                row_item = actual[sheet_name].cell(row, 2).value
                row_date = actual[sheet_name].cell(row, 3).value
                if isinstance(row_date, datetime.datetime):
                    row_date = row_date.date()
                normalized_row_item = "".join(
                    str(row_item).replace("\u00a0", " ").split()
                ).upper() if row_item is not None else ""
                if normalized_row_item == normalized and row_date == target_date:
                    matching_values.append(actual[sheet_name].cell(row, column).value)
        assert len(matching_values) == 1, (item, target_date, matching_values)
        return matching_values[0]

    for sheet_name in actual.sheetnames:
        for target_date in (DATE_4, DATE_5):
            actual_rows = {
                row for row in range(4, actual[sheet_name].max_row + 1)
                if (actual[sheet_name].cell(row, 3).value.date()
                    if isinstance(actual[sheet_name].cell(row, 3).value, datetime.datetime)
                    else actual[sheet_name].cell(row, 3).value) == target_date
            }
            manual_rows = {
                row for row in range(4, manual[sheet_name].max_row + 1)
                if (manual[sheet_name].cell(row, 3).value.date()
                    if isinstance(manual[sheet_name].cell(row, 3).value, datetime.datetime)
                    else manual[sheet_name].cell(row, 3).value) == target_date
            }
            assert actual_rows == manual_rows
            for row in actual_rows:
                for column in (6, 11, 16):
                    assert actual[sheet_name].cell(row, column).value == manual[sheet_name].cell(row, column).value
                assert actual[sheet_name].cell(row, 11).value == 0

    assert item_value("DA15", DATE_4, 6) == 1569
    assert item_value("DA15", DATE_5, 6) == 1038
    assert item_value("DA15", DATE_4, 16) == 722
    assert item_value("DA15", DATE_5, 16) == 53
    assert item_value("CY24", DATE_4, 6) == 901
    assert item_value("CY24", DATE_5, 6) == 951
    assert item_value("CU71", DATE_4, 6) == 0
    assert item_value("CU71", DATE_4, 16) == 1
    assert item_value("CY25", DATE_5, 16) == 3489
