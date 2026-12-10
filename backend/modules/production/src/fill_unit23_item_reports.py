#!/usr/bin/env python3
import datetime
import json
import math
import os
import re
import sys
from collections import defaultdict

import openpyxl

from unit23_item_matching import (
    index_destination,
    issue,
    normalize_header,
    normalize_item,
    parse_date,
    source_item_issues,
    write_process_date,
)


def fail(message):
    print(json.dumps({"error": message}), file=sys.stderr)
    sys.exit(1)


def parse_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    if isinstance(value, str):
        text = value.strip().replace(",", "").replace("$", "").replace("\xa0", "")
        if not text:
            return None
        try:
            number = float(text)
            return number if math.isfinite(number) else None
        except ValueError:
            return None
    return None


def load_excel_workbook(filepath):
    if filepath.lower().endswith(".xls"):
        try:
            with open(filepath, "rb") as source_file:
                signature = source_file.read(8)
            if signature != b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
                fail("Report '{}' is not a valid .xls BIFF file.".format(os.path.basename(filepath)))
        except OSError as exc:
            fail("Could not open report '{}': {}".format(os.path.basename(filepath), exc))
    try:
        return openpyxl.load_workbook(filepath, data_only=False)
    except Exception as exc:
        if not filepath.lower().endswith(".xls"):
            raise exc
        try:
            import xlrd
        except ImportError:
            fail("Could not read .xls file: xlrd module is not installed.")
        try:
            legacy = xlrd.open_workbook(filepath)
        except Exception as xl_exc:
            fail("Could not open .xls report: {}".format(xl_exc))

        workbook = openpyxl.Workbook()
        workbook.remove(workbook.active)
        for sheet_name in legacy.sheet_names():
            sheet = legacy.sheet_by_name(sheet_name)
            converted = workbook.create_sheet(title=sheet_name)
            for row_index in range(sheet.nrows):
                for col_index in range(sheet.ncols):
                    value = sheet.cell_value(row_index, col_index)
                    if sheet.cell_type(row_index, col_index) == xlrd.XL_CELL_DATE:
                        try:
                            value = datetime.datetime(*xlrd.xldate_as_tuple(value, legacy.datemode))
                        except Exception:
                            pass
                    elif sheet.cell_type(row_index, col_index) == xlrd.XL_CELL_EMPTY:
                        value = None
                    converted.cell(row=row_index + 1, column=col_index + 1, value=value)
        return workbook


def main():
    if len(sys.argv) != 6:
        fail("Usage: fill_unit23_item_reports.py <workbook> <report> <output> <washing|packing> <YYYY-MM-DD>")

    workbook_path, report_path, output_path, process, date_text = sys.argv[1:6]
    if process not in ("washing", "packing"):
        fail("Process must be washing or packing.")
    try:
        target_date = datetime.datetime.strptime(date_text, "%Y-%m-%d").date()
    except ValueError:
        fail("Invalid report date: {}. Use YYYY-MM-DD.".format(date_text))

    try:
        workbook = openpyxl.load_workbook(workbook_path, data_only=False)
    except Exception as exc:
        fail("Could not open destination workbook: {}".format(exc))

    try:
        report_workbook = load_excel_workbook(report_path)
    except Exception as exc:
        fail("Could not open report '{}': {}".format(os.path.basename(report_path), exc))

    source_sheet = report_workbook.worksheets[0]
    source_rows = list(source_sheet.iter_rows(values_only=True))
    if not source_rows:
        fail("Report '{}' has an empty worksheet.".format(os.path.basename(report_path)))

    normalized_headers = [normalize_header(value) for value in source_rows[0]]
    item_aliases = ("ITEM", "ITEM#", "ITEM NO")
    item_index = next(
        (normalized_headers.index(alias) for alias in item_aliases if alias in normalized_headers),
        None,
    )
    quantity_index = normalized_headers.index("REPORTED QTY") if "REPORTED QTY" in normalized_headers else None
    if item_index is None or quantity_index is None:
        missing = []
        if item_index is None:
            missing.append("ITEM")
        if quantity_index is None:
            missing.append("REPORTED QTY")
        fail("Report '{}' is missing required header(s): {}.".format(
            os.path.basename(report_path), ", ".join(missing)))

    buyer_index = normalized_headers.index("BUYER") if "BUYER" in normalized_headers else None

    totals_pattern = re.compile(r"^(TOTAL|SUBTOTAL|GRAND TOTAL|SUM)(?:\s|$)", re.I)
    aggregates = defaultdict(float)
    source_records = defaultdict(list)
    unwritten_records = []
    report_name = os.path.basename(report_path)
    for row_number, row in enumerate(source_rows[1:], start=2):
        if all(value is None or (isinstance(value, str) and not value.strip()) for value in row):
            unwritten_records.append(issue(
                "Skipped total/blank row", date=date_text,
                file=report_name, row=row_number,
            ))
            continue
        item_value = row[item_index] if item_index < len(row) else None
        item_text = normalize_item(item_value)
        row_text = " ".join("" if value is None else str(value) for value in row)
        if totals_pattern.search(row_text.strip()):
            unwritten_records.append(issue(
                "Skipped total/blank row", item=item_text, date=date_text,
                file=report_name, row=row_number,
            ))
            continue

        quantity_value = row[quantity_index] if quantity_index < len(row) else None
        quantity = parse_number(quantity_value)
        if not item_text:
            unwritten_records.append(issue(
                "Skipped total/blank row", date=date_text,
                file=report_name, row=row_number,
                detail="Report row has no Item value.",
            ))
            continue
        if quantity is None:
            buyer = (
                str(row[buyer_index]).strip()
                if buyer_index is not None and buyer_index < len(row) and row[buyer_index] is not None
                else ""
            )
            unwritten_records.append(issue(
                "Invalid quantity", item=item_text, date=date_text,
                file=report_name, row=row_number, buyer=buyer,
            ))
            continue

        buyer = (
            str(row[buyer_index]).strip()
            if buyer_index is not None and buyer_index < len(row) and row[buyer_index] is not None
            else ""
        )
        aggregates[item_text] += quantity
        source_records[item_text].append({
            "row": row_number,
            "quantity": quantity,
            "buyer": buyer,
        })

    sheets_by_item, rows_by_date = index_destination(workbook)
    target_column = 11 if process == "washing" else 16
    cells_written, sheets_written = write_process_date(
        workbook,
        process_date=target_date,
        target_column=target_column,
        quantities_by_item=aggregates,
        sheets_by_item=sheets_by_item,
        rows_by_date=rows_by_date,
    )
    unwritten_records.extend(source_item_issues(
        source_records,
        sheets_by_item,
        rows_by_date,
        target_date,
        date_text,
        report_name,
    ))

    try:
        workbook.save(output_path)
    except Exception as exc:
        fail("Could not save updated workbook: {}".format(exc))

    print(json.dumps({
        "success": True,
        "process": process,
        "targetDate": date_text,
        "cellsWritten": cells_written,
        "sheetsUpdated": len(sheets_written),
        "styleSheetsUpdated": sorted(sheets_written),
        "unwrittenRecords": unwritten_records,
        "unmatchedItems": [
            record for record in unwritten_records
            if record["reason"] == "No sheet for this item"
        ],
        "ambiguousItems": [
            record for record in unwritten_records
            if record["reason"] == "Ambiguous item"
        ],
        "missingDestinationDates": [
            record for record in unwritten_records
            if record["reason"] == "Date row not found"
        ],
    }))


if __name__ == "__main__":
    main()
