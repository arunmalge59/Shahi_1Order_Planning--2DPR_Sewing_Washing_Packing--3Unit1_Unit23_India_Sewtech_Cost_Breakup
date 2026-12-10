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


def parse_quantity(value):
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    if isinstance(value, str):
        try:
            number = float(value.replace(",", "").strip())
            return number if math.isfinite(number) else None
        except ValueError:
            return None
    return None


def is_summary_or_total(row):
    labels = {"SUMMARY", "TOTAL", "SUBTOTAL", "GRAND TOTAL", "SUM"}
    for value in row:
        text = str(value).strip().upper() if value is not None else ""
        if text in labels or re.match(r"^(TOTAL|SUBTOTAL|GRAND TOTAL|SUM)(?:\s|$)", text):
            return True
    return False


def main():
    if len(sys.argv) != 4:
        fail("Usage: fill_unit23_sewing.py <workbook> <line_plan> <output>")

    workbook_path, report_path, output_path = sys.argv[1:4]
    try:
        workbook = openpyxl.load_workbook(workbook_path)
        report_workbook = openpyxl.load_workbook(report_path, data_only=True, read_only=True)
    except Exception as exc:
        fail("Could not open workbook or sewing report: {}".format(exc))

    source_sheet = next(
        (sheet for sheet in report_workbook.worksheets if sheet.max_row > 0),
        None,
    )
    if source_sheet is None:
        fail("Sewing report has no worksheet.")

    rows = list(source_sheet.iter_rows(values_only=True))
    if not rows:
        fail("Sewing report is empty.")

    headers = [normalize_header(value) for value in rows[0]]

    def find_column(aliases):
        return next((headers.index(name) for name in aliases if name in headers), None)

    date_index = find_column(("DATE",))
    item_index = find_column(("ITEM#", "ITEM", "ITEM NO"))
    production_index = find_column(("PRODUCTION",))
    missing = [
        name for name, index in (
            ("DATE", date_index), ("ITEM#/ITEM/ITEM NO", item_index),
            ("PRODUCTION", production_index),
        ) if index is None
    ]
    if missing:
        fail("Sewing report is missing required header(s): {}.".format(", ".join(missing)))

    report_name = os.path.basename(report_path)
    issues = []
    processed_dates = set()
    quantities_by_date = defaultdict(lambda: defaultdict(float))
    source_records = defaultdict(lambda: defaultdict(list))
    row_count = 0

    for row_number, row in enumerate(rows[1:], start=2):
        date_value = row[date_index] if date_index < len(row) else None
        production_date = parse_date(date_value)
        if production_date:
            processed_dates.add(production_date)

        if not any(value is not None and str(value).strip() for value in row):
            issues.append(issue(
                "Skipped total/blank row", date=str(production_date or ""),
                file=report_name, row=row_number,
            ))
            continue
        if is_summary_or_total(row):
            issues.append(issue(
                "Skipped total/blank row", date=str(production_date or ""),
                file=report_name, row=row_number,
            ))
            continue

        item_value = row[item_index] if item_index < len(row) else None
        item = normalize_item(item_value)
        if not production_date:
            issues.append(issue(
                "Date row not found", item=item, date=str(date_value or ""),
                file=report_name, row=row_number,
            ))
            continue
        if not item:
            issues.append(issue(
                "Skipped total/blank row", date=str(production_date),
                file=report_name, row=row_number,
            ))
            continue

        production_value = row[production_index] if production_index < len(row) else None
        quantity = parse_quantity(production_value)
        if quantity is None:
            issues.append(issue(
                "Invalid quantity", item=item, date=production_date.isoformat(),
                file=report_name, row=row_number,
            ))
            continue

        quantities_by_date[production_date][item] += quantity
        source_records[production_date][item].append({
            "row": row_number,
            "quantity": quantity,
        })
        row_count += 1

    sheets_by_item, rows_by_date = index_destination(workbook)
    cells_written = 0
    updated_sheets = set()
    for production_date in sorted(processed_dates):
        current_quantities = quantities_by_date[production_date]
        written, sheets = write_process_date(
            workbook,
            process_date=production_date,
            target_column=6,
            quantities_by_item=current_quantities,
            sheets_by_item=sheets_by_item,
            rows_by_date=rows_by_date,
        )
        cells_written += written
        updated_sheets.update(sheets)
        issues.extend(source_item_issues(
            source_records[production_date],
            sheets_by_item,
            rows_by_date,
            production_date,
            production_date.isoformat(),
            report_name,
        ))

    try:
        workbook.save(output_path)
    except Exception as exc:
        fail("Could not save updated workbook: {}".format(exc))

    print(json.dumps({
        "success": True,
        "process": "sewing",
        "cellsFilled": cells_written,
        "cellsWritten": cells_written,
        "sheetsUpdated": len(updated_sheets),
        "styleSheetsUpdated": sorted(updated_sheets),
        "sourceRowsProcessed": row_count,
        "processedDates": [date.isoformat() for date in sorted(processed_dates)],
        "unwrittenRecords": issues,
    }))


if __name__ == "__main__":
    main()
