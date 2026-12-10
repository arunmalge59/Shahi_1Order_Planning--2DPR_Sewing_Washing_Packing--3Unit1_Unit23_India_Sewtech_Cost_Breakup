#!/usr/bin/env python3
"""
fill_actuals.py -- fill Sewing Actuals into a previously-generated
Plan vs Actuals workbook, using a "linewise performance report".

Usage:
    python3 fill_actuals.py <generated_workbook.xlsx> <performance_report.xlsx> <output.xlsx>
"""
import sys
import json
import datetime
import re
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment


SEASON_SUFFIX = re.compile(r"-[A-Za-z]{2}'?\d{2}$")


def normalize_item_key(value):
    if value is None:
        return ""
    return re.sub(r"[\s\-_]+", "", str(value).replace("\u00a0", " ").strip().upper())


def split_sheet_items(value):
    if value is None or not str(value).strip():
        return []
    items = []
    for part in re.split(r"[&,/]", str(value)):
        item = normalize_item_key(part)
        if item and item not in items:
            items.append(item)
    return items


def fail(message):
    print(json.dumps({"error": message}), file=sys.stderr)
    sys.exit(1)


def parse_report_date(v):
    if isinstance(v, datetime.datetime):
        return v.date()
    if isinstance(v, datetime.date):
        return v
    if isinstance(v, str):
        v_str = v.strip()
        for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d-%b-%Y", "%d/%m/%Y", "%m/%d/%Y", "%d-%b-%y", "%Y/%m/%d"):
            try:
                return datetime.datetime.strptime(v_str, fmt).date()
            except ValueError:
                continue
    return None


def load_excel_workbook(filepath, data_only=True):
    try:
        return openpyxl.load_workbook(filepath, data_only=data_only)
    except Exception as e:
        err_msg = str(e).lower()
        if "xls" in err_msg or filepath.lower().endswith(".xls"):
            try:
                import xlrd
            except ImportError:
                fail("Could not read .xls file: xlrd module is not installed.")

            try:
                wb_xls = xlrd.open_workbook(filepath)
            except Exception as ex_xls:
                fail(f"Could not open .xls file: {ex_xls}")

            wb_out = openpyxl.Workbook()
            wb_out.remove(wb_out.active)

            for sheet_name in wb_xls.sheet_names():
                sheet_xls = wb_xls.sheet_by_name(sheet_name)
                ws_out = wb_out.create_sheet(title=sheet_name)
                for r in range(sheet_xls.nrows):
                    row_vals = []
                    for c in range(sheet_xls.ncols):
                        cell_val = sheet_xls.cell_value(r, c)
                        cell_type = sheet_xls.cell_type(r, c)
                        if cell_type == xlrd.XL_CELL_DATE:
                            try:
                                dt_tuple = xlrd.xldate_as_tuple(cell_val, wb_xls.datemode)
                                if dt_tuple[0] == 0:
                                    cell_val = datetime.time(*dt_tuple[3:])
                                else:
                                    cell_val = datetime.datetime(*dt_tuple)
                            except Exception:
                                pass
                        elif cell_type in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                            cell_val = None
                        elif cell_type == xlrd.XL_CELL_NUMBER:
                            if isinstance(cell_val, float) and cell_val.is_integer():
                                cell_val = int(cell_val)
                        row_vals.append(cell_val)
                    ws_out.append(row_vals)
            return wb_out
        else:
            raise e


def main():
    if len(sys.argv) < 3:
        fail("Usage: fill_actuals.py <generated_workbook.xlsx> <performance_report.xlsx> <output.xlsx> [--unit1-season-suffix]")

    workbook_path = sys.argv[1]
    report_path = sys.argv[2]
    out_path = sys.argv[3] if len(sys.argv) >= 4 else "output.xlsx"
    unit1_season_suffix = "--unit1-season-suffix" in sys.argv[4:]

    try:
        wb = openpyxl.load_workbook(workbook_path)
    except Exception as e:
        fail(f"Could not open the generated workbook: {e}")

    try:
        wb_perf = load_excel_workbook(report_path, data_only=True)
    except Exception as e:
        fail(f"Could not open the performance report: {e}")

    ws_perf = wb_perf.worksheets[0]
    perf_rows = list(ws_perf.iter_rows(values_only=True))
    if not perf_rows:
        fail("Performance report sheet is empty.")

    perf_header = [str(h).strip().upper() if h else h for h in perf_rows[0]]

    def find_col(*names):
        for name in names:
            if name in perf_header:
                return perf_header.index(name)
        return None

    date_idx = find_col("DATE")
    item_idx = find_col("ITEM#", "ITEM NO", "ITEM NO.", "ITEM")
    style_idx = find_col("STYLE NO", "STYLE")
    prod_idx = find_col("PRODUCTION")

    if not unit1_season_suffix:
        item_idx = None
    if date_idx is None or prod_idx is None or (item_idx is None and style_idx is None):
        if unit1_season_suffix:
            fail("Performance report is missing DATE, PRODUCTION, or both ITEM# and STYLE NO columns.")
        fail("Performance report is missing DATE, STYLE NO, or PRODUCTION columns.")

    sheet_names = wb.sheetnames
    sheet_items = {
        name: split_sheet_items(wb[name].cell(row=4, column=2).value)
        if unit1_season_suffix else []
        for name in sheet_names
    }
    sheets_by_item = defaultdict(list)
    for name, items in sheet_items.items():
        for item in items:
            sheets_by_item[item].append(name)

    combined_bases = set()
    for name in sheet_names:
        if name.endswith("-Jacket"):
            base = name[:-len("-Jacket")]
            if (
                f"{base}-Pant" in sheet_names
                and not sheet_items[name]
                and not sheet_items[f"{base}-Pant"]
            ):
                combined_bases.add(base)

    def resolve_targets(raw_style):
        if raw_style in sheet_names and not sheet_items[raw_style]:
            return [("direct", raw_style)]
        if raw_style in combined_bases:
            return [("combined", raw_style)]
        matches = [
            (len(sn), "direct", sn)
            for sn in sheet_names
            if not sheet_items[sn] and raw_style.startswith(sn)
        ]
        matches.extend(
            (len(base), "combined", base)
            for base in combined_bases
            if raw_style.startswith(base)
        )
        if unit1_season_suffix:
            for sheet_name in sheet_names:
                normalized = SEASON_SUFFIX.sub("", sheet_name)
                if not sheet_items[sheet_name] and normalized != sheet_name and raw_style.startswith(normalized):
                    matches.append((len(normalized), "direct", sheet_name))
            for base in combined_bases:
                normalized = SEASON_SUFFIX.sub("", base)
                if normalized != base and raw_style.startswith(normalized):
                    matches.append((len(normalized), "combined", base))
        if matches:
            _, kind, key = max(matches, key=lambda match: (match[0], match[1] == "direct"))
            return [(kind, key)]
        return []

    sheet_daily = defaultdict(lambda: defaultdict(int))
    combined_daily = defaultdict(lambda: defaultdict(int))
    unmatched_styles = set()
    captured_by_key = defaultdict(int)
    ignored_by_key = defaultdict(int)
    ignored_reason_by_key = {}
    seen_items_by_date = defaultdict(set)
    duplicate_sheets_by_date = defaultdict(set)
    style_backup_sheets = set()
    skipped_rows = 0
    skipped_rows_by_date = defaultdict(int)

    # Every date that actually appears in the uploaded performance report,
    # regardless of which style it belongs to. This is what tells us the
    # upload "covers" that date -- so any style with no row on that date
    # should get a real 0, not a blank. Dates that never appear here were
    # simply not uploaded yet, and must stay blank.
    uploaded_dates = set()

    for row in perf_rows[1:]:
        d = parse_report_date(row[date_idx])
        if d is not None:
            uploaded_dates.add(d)
        if unit1_season_suffix and any(
            str(value).strip().upper() == "SUMMARY" for value in row if value is not None
        ):
            skipped_rows += 1
            if d is not None:
                skipped_rows_by_date[d] += 1
            continue
        if d is None:
            continue
        prod = row[prod_idx] or 0
        raw_style = row[style_idx] if style_idx is not None and style_idx < len(row) else None
        raw_style = str(raw_style).strip() if raw_style else ""
        item = normalize_item_key(row[item_idx] if item_idx is not None and item_idx < len(row) else None)

        if item and item_idx is not None:
            seen_items_by_date[d].add(item)
            matching_sheets = sheets_by_item.get(item, [])
            if len(matching_sheets) > 1:
                duplicate_sheets_by_date[d].update(matching_sheets)
                ignored_key = (d, item, "Two sheets share this item, not written")
                ignored_by_key[ignored_key] += prod
                ignored_reason_by_key[ignored_key] = raw_style
                unmatched_styles.add(raw_style or item)
                continue
            if matching_sheets:
                sheet_daily[matching_sheets[0]][d] += prod
                captured_by_key[(d, item, matching_sheets[0], "by item number")] += prod
                continue
            ignored_key = (d, item, "No sheet in your workbook for this item")
            ignored_by_key[ignored_key] += prod
            ignored_reason_by_key[ignored_key] = raw_style
            unmatched_styles.add(raw_style or item)
            continue

        targets = resolve_targets(raw_style) if raw_style else []
        if not targets:
            label = raw_style or item
            if label:
                unmatched_styles.add(label)
                ignored_key = (d, item or label, "No sheet in your workbook for this item")
                ignored_by_key[ignored_key] += prod
                ignored_reason_by_key[ignored_key] = raw_style
            else:
                skipped_rows += 1
            continue

        for kind, key in targets:
            if unit1_season_suffix:
                style_backup_sheets.update(
                    [key] if kind == "direct" else [f"{key}-Jacket", f"{key}-Pant"]
                )
            if kind == "direct":
                sheet_daily[key][d] += prod
                captured_by_key[(d, raw_style, key, "by style name, backup")] += prod
            else:
                combined_daily[key][d] += prod

    for base, by_date in combined_daily.items():
        jacket_sheet = f"{base}-Jacket"
        pant_sheet = f"{base}-Pant"
        for d, total in by_date.items():
            jacket_qty = round(total / 2)
            pant_qty = total - jacket_qty
            sheet_daily[jacket_sheet][d] += jacket_qty
            sheet_daily[pant_sheet][d] += pant_qty
            captured_by_key[(d, base, jacket_sheet, "by style name, backup")] += jacket_qty
            captured_by_key[(d, base, pant_sheet, "by style name, backup")] += pant_qty

    sheets_updated = 0
    cells_filled = 0
    updated_sheets = []
    center_align = Alignment(horizontal='center', vertical='center')
    not_in_report = defaultdict(list)

    valid_uploaded_dates = [ud for ud in uploaded_dates if isinstance(ud, datetime.date)]
    max_uploaded_date = max(valid_uploaded_dates) if valid_uploaded_dates else None

    for sheet_name in sheet_names:
        ws = wb[sheet_name]
        daily = sheet_daily.get(sheet_name)
        touched = False
        last_date_row = 4

        for r in range(4, ws.max_row + 1):
            date_val = ws.cell(row=r, column=3).value
            if date_val is None:
                continue

            last_date_row = r
            parsed_d = parse_report_date(date_val)
            d = parsed_d if parsed_d is not None else (date_val.date() if hasattr(date_val, "date") else date_val)

            # Sewing Actuals = column F (Col 6)
            f_cell = ws.cell(row=r, column=6)
            f_cell.alignment = center_align

            if d in uploaded_dates:
                # This date was covered by the uploaded report. Use the
                # matched production qty if we found one for this style;
                # otherwise this style genuinely had zero production that
                # day, so record a real 0 instead of leaving it blank.
                if not (
                    sheet_name in duplicate_sheets_by_date[d]
                    and not (daily and d in daily)
                ):
                    f_cell.value = daily[d] if (daily and d in daily) else 0
                    cells_filled += 1
                    touched = True
                if not sheet_items[sheet_name] and sheet_name not in style_backup_sheets:
                    pass
                elif sheet_items[sheet_name] and not any(
                    item in seen_items_by_date[d] for item in sheet_items[sheet_name]
                ):
                    not_in_report[(d, sheet_name)] = list(sheet_items[sheet_name])
            elif max_uploaded_date and isinstance(d, datetime.date) and d > max_uploaded_date:
                # Date is past the maximum uploaded date -> clear actuals
                f_cell.value = None

            # Preserve & re-assert exact IF(ISNUMBER(...)) formulas across ALL 3 blocks for every row 4..max_row
            ws.cell(row=r, column=5, value=f'=IF(ISNUMBER(F{r}),SUM($D$4:D{r}),"")')     # E: Sew Cum Plan
            ws.cell(row=r, column=7, value=f'=IF(ISNUMBER(F{r}),SUM($F$4:F{r}),"")')     # G: Sew Cum Actual
            ws.cell(row=r, column=8, value=f'=IF(ISNUMBER(G{r}),N(E{r})-G{r},"")')      # H: Sew Deviation (blank Cum Plan treated as 0)
            ws.cell(row=r, column=10, value=f'=IF(ISNUMBER(K{r}),SUM($I$4:I{r}),"")')   # J: Wash Cum Plan
            ws.cell(row=r, column=12, value=f'=IF(ISNUMBER(K{r}),SUM($K$4:K{r}),"")')   # L: Wash Cum Actual
            ws.cell(row=r, column=13, value=f'=IF(ISNUMBER(L{r}),N(J{r})-L{r},"")')     # M: Wash Deviation (blank Cum Plan treated as 0)
            ws.cell(row=r, column=15, value=f'=IF(ISNUMBER(P{r}),SUM($N$4:N{r}),"")')   # O: Pack Cum Plan
            ws.cell(row=r, column=17, value=f'=IF(ISNUMBER(P{r}),SUM($P$4:P{r}),"")')   # Q: Pack Cum Actual
            ws.cell(row=r, column=18, value=f'=IF(ISNUMBER(Q{r}),N(O{r})-Q{r},"")')     # R: Pack Deviation (blank Cum Plan treated as 0)

            for col_idx in (5, 7, 8, 10, 12, 13, 15, 17, 18):
                ws.cell(row=r, column=col_idx).alignment = center_align

        # NOTE: Order Summary columns (T to AB) are intentionally NOT touched here.
        # That section (Style, X-fty, Qty, Sewing completed, Bal to sew, Wash
        # completed, Bal to Wash, Pack completed, Bal to Pack) is maintained
        # manually by the user in the uploaded Existing Workbook and must be
        # returned exactly as uploaded -- this script only fills the Sewing
        # Details / Wash Details / Pack Details block (columns A-R).

        if touched:
            sheets_updated += 1
            updated_sheets.append(sheet_name)

    try:
        wb.save(out_path)
    except Exception as e:
        fail(f"Could not save output file: {e}")

    captured_groups = {}
    for key, quantity in captured_by_key.items():
        group_key = (key[0], key[2], key[3])
        group = captured_groups.setdefault(group_key, {
            "date": str(key[0]), "sheet": key[2], "items": {},
            "quantity": 0, "matchedBy": key[3],
        })
        group["items"][key[1]] = group["items"].get(key[1], 0) + quantity
        group["quantity"] += quantity
    captured_summary = []
    for group in captured_groups.values():
        item_numbers = sorted(group["items"])
        group["item"] = ", ".join(item_numbers)
        group["items"] = [
            {"item": item, "quantity": group["items"][item]}
            for item in item_numbers
        ]
        captured_summary.append(group)
    captured_summary.sort(key=lambda item: (item["date"], item["sheet"]))
    ignored_summary = [
        {
            "date": str(key[0]), "item": key[1], "style": ignored_reason_by_key[key],
            "quantity": value, "reason": key[2],
        }
        for key, value in sorted(ignored_by_key.items(), key=lambda entry: tuple(map(str, entry[0])))
    ]
    not_in_report_summary = [
        {"date": str(key[0]), "sheet": key[1], "items": value, "quantity": 0}
        for key, value in sorted(not_in_report.items(), key=lambda entry: tuple(map(str, entry[0])))
    ]
    dates_summary = []
    for report_date in sorted(uploaded_dates):
        date_key = str(report_date)
        dates_summary.append({
            "date": date_key,
            "captured": [item for item in captured_summary if item["date"] == date_key],
            "ignored": [item for item in ignored_summary if item["date"] == date_key],
            "notInReport": [item for item in not_in_report_summary if item["date"] == date_key],
            "skippedRows": skipped_rows_by_date[report_date],
        })

    print(json.dumps({
        "success": True,
        "process": "sewing",
        "sheetsUpdated": sheets_updated,
        "styleSheetsUpdated": updated_sheets,
        "cellsFilled": cells_filled,
        "combinedSplitStyles": sorted(combined_daily.keys()),
        "unmatchedStyles": sorted(unmatched_styles),
        "captured": captured_summary,
        "ignored": ignored_summary,
        "notInReport": not_in_report_summary,
        "skippedRows": skipped_rows,
        "styleNameBackupSheets": sorted(style_backup_sheets),
        "sheetsWithoutUsableItem": sorted(
            name for name, items in sheet_items.items() if not items
        ) if unit1_season_suffix else [],
        "warnings": sum(
            1 for key in ignored_by_key if key[2] == "Two sheets share this item, not written"
        ),
        "dates": dates_summary,
    }))


if __name__ == "__main__":
    main()