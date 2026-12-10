#!/usr/bin/env python3
import datetime
import re
from collections import defaultdict

from openpyxl.styles import Alignment


def normalize_item(value):
    if value is None:
        return ""
    return "".join(str(value).replace("\u00a0", " ").strip().split()).upper()


def parse_date(value):
    if isinstance(value, datetime.datetime):
        return value.date()
    if isinstance(value, datetime.date):
        return value
    if isinstance(value, str):
        text = value.strip()
        for fmt in (
            "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%m/%d/%Y",
            "%d-%b-%Y", "%d-%b-%y", "%Y/%m/%d",
        ):
            try:
                return datetime.datetime.strptime(text, fmt).date()
            except ValueError:
                pass
    return None


def index_destination(workbook):
    sheets_by_item = defaultdict(set)
    rows_by_date = defaultdict(list)

    for worksheet in workbook.worksheets:
        for row_number in range(4, worksheet.max_row + 1):
            item = normalize_item(worksheet.cell(row=row_number, column=2).value)
            date = parse_date(worksheet.cell(row=row_number, column=3).value)
            if item:
                sheets_by_item[item].add(worksheet.title)
            if date:
                rows_by_date[date].append({
                    "sheet": worksheet.title,
                    "row": row_number,
                    "item": item,
                })

    return sheets_by_item, rows_by_date


def issue(reason, *, item="", quantity=None, date="", file="", row=None,
          sheets=None, detail="", item_column_missing=False, buyer=""):
    result = {
        "reason": reason,
        "item": item,
        "date": date,
        "file": file,
        "itemColumnMissing": bool(item_column_missing),
    }
    if quantity is not None:
        result["quantity"] = quantity
    if row is not None:
        result["row"] = row
    if sheets:
        result["sheets"] = sorted(sheets)
    if detail:
        result["detail"] = detail
    if buyer:
        result["buyer"] = buyer
    return result


def write_process_date(workbook, *, process_date, target_column,
                       quantities_by_item, sheets_by_item, rows_by_date):
    ambiguous_items = {
        item for item, sheets in sheets_by_item.items() if len(sheets) > 1
    }
    updated_sheets = set()
    cells_written = 0

    for destination in rows_by_date.get(process_date, []):
        item = destination["item"]
        if not item or item in ambiguous_items:
            continue
        if len(sheets_by_item.get(item, ())) != 1:
            continue

        worksheet = workbook[destination["sheet"]]
        cell = worksheet.cell(row=destination["row"], column=target_column)
        quantity = quantities_by_item.get(item, 0)
        cell.value = int(quantity) if float(quantity).is_integer() else quantity
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cells_written += 1
        updated_sheets.add(destination["sheet"])

    return cells_written, updated_sheets


def source_item_issues(item_rows, sheets_by_item, rows_by_date, process_date,
                       report_date_text, report_name):
    issues = []
    date_rows = rows_by_date.get(process_date, [])

    for item, records in item_rows.items():
        candidate_sheets = sheets_by_item.get(item, set())
        matching_rows = [
            row for row in date_rows
            if row["item"] == item and row["sheet"] in candidate_sheets
        ]
        if not candidate_sheets:
            for record in records:
                issues.append(issue(
                    "No sheet for this item", item=item,
                    quantity=record.get("quantity"), date=report_date_text,
                    file=report_name, row=record["row"],
                    detail="A date row exists but Item No. was not found in column B."
                    if date_rows else "",
                    item_column_missing=bool(date_rows),
                    buyer=record.get("buyer", ""),
                ))
        elif len(candidate_sheets) > 1:
            for record in records:
                issues.append(issue(
                    "Ambiguous item", item=item,
                    quantity=record.get("quantity"), date=report_date_text,
                    file=report_name, row=record["row"],
                    sheets=candidate_sheets,
                    buyer=record.get("buyer", ""),
                ))
        elif not matching_rows:
            candidate = next(iter(candidate_sheets))
            sheet_date_rows = [
                row for row in date_rows if row["sheet"] == candidate
            ]
            for record in records:
                issues.append(issue(
                    "Date row not found", item=item,
                    quantity=record.get("quantity"), date=report_date_text,
                    file=report_name, row=record["row"],
                    sheets=[candidate],
                    detail="A date row exists, but Item No. is missing or does not match in column B."
                    if sheet_date_rows else "",
                    item_column_missing=bool(sheet_date_rows),
                    buyer=record.get("buyer", ""),
                ))

    return issues


def normalize_header(value):
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).replace("\u00a0", " ").strip()).upper().rstrip(".")
