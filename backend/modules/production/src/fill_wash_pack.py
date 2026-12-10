#!/usr/bin/env python3
"""
fill_wash_pack.py -- fill Wash & Pack Actuals into a previously-generated
Plan vs Actuals workbook using a Wash & Pack Daily Performance Report (.xlsx).

Usage:
    python3 fill_wash_pack.py <generated_workbook.xlsx> <wash_pack_report.xlsx> <output.xlsx> [--unit1-style-matching]
"""
import sys
import os
import re
import json
import math
import datetime
from collections import defaultdict

import openpyxl
from openpyxl.styles import Alignment


def fail(message):
    print(json.dumps({"error": message}), file=sys.stderr)
    sys.exit(1)


MONTH_MAP = {
    'jan': 1, 'january': 1,
    'feb': 2, 'february': 2,
    'mar': 3, 'march': 3,
    'apr': 4, 'april': 4,
    'may': 5,
    'jun': 6, 'june': 6,
    'jul': 7, 'july': 7,
    'aug': 8, 'august': 8,
    'sep': 9, 'sept': 9, 'september': 9,
    'oct': 10, 'october': 10,
    'nov': 11, 'november': 11,
    'dec': 12, 'december': 12
}


def parse_date_from_string(text, ref_year=None):
    if not text:
        return None

    cleaned = os.path.splitext(os.path.basename(str(text)))[0]
    cleaned = re.sub(r'\(\d+\)', '', cleaned).strip()
    y_ref = ref_year or datetime.date.today().year

    # 1. Full date pattern: YYYY-MM-DD or YYYY_MM_DD
    m = re.search(r'(\d{4})[-_./](\d{1,2})[-_./](\d{1,2})', cleaned)
    if m:
        y, mth, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(y, mth, d)
        except ValueError:
            pass

    # 2. Full date pattern: DD-MM-YYYY or DD_MM_YYYY
    m = re.search(r'(\d{1,2})[-_./](\d{1,2})[-_./](\d{4})', cleaned)
    if m:
        d, mth, y = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            return datetime.date(y, mth, d)
        except ValueError:
            pass

    # 3. Date with text month: DD-Mon-YYYY (e.g. 03-Sep-2026)
    m = re.search(r'(\d{1,2})[-_.\s]+([A-Za-z]{3,9})[-_.\s]+(\d{2,4})', cleaned)
    if m:
        d_str, m_str, y_str = m.group(1), m.group(2), m.group(3)
        mth = MONTH_MAP.get(m_str.lower())
        if mth:
            y = int(y_str) if len(y_str) == 4 else 2000 + int(y_str)
            try:
                return datetime.date(y, mth, int(d_str))
            except ValueError:
                pass

    # 4. Mon-DD-YYYY or Mon DD YYYY
    m = re.search(r'([A-Za-z]{3,9})[-_.\s]+(\d{1,2})[-_.\s]+(\d{2,4})', cleaned)
    if m:
        m_str, d_str, y_str = m.group(1), m.group(2), m.group(3)
        mth = MONTH_MAP.get(m_str.lower())
        if mth:
            y = int(y_str) if len(y_str) == 4 else 2000 + int(y_str)
            try:
                return datetime.date(y, mth, int(d_str))
            except ValueError:
                pass

    # 5. DD-Mon or DD Mon or DD_Mon (e.g. 3-sep-U1, 1-sep-UI, 5-sep-U1)
    m = re.search(r'(\d{1,2})[-_.\s]*([A-Za-z]{3,9})(?=[-_.\s]|$)', cleaned)
    if m:
        d_str, m_str = m.group(1), m.group(2)
        mth = MONTH_MAP.get(m_str.lower())
        if mth:
            try:
                return datetime.date(y_ref, mth, int(d_str))
            except ValueError:
                pass

    # 6. Mon-DD or Mon DD or Mon_DD (e.g. SEP 15, SEP-15, DPR SEP 15)
    m = re.search(r'([A-Za-z]{3,9})[-_.\s]*(\d{1,2})(?=[-_.\s]|$)', cleaned)
    if m:
        m_str, d_str = m.group(1), m.group(2)
        mth = MONTH_MAP.get(m_str.lower())
        if mth:
            try:
                return datetime.date(y_ref, mth, int(d_str))
            except ValueError:
                pass

    # 7. Short date pattern: DD-MM or DD_MM (e.g. wash_pack_03_9)
    m = re.search(r'(\d{1,2})[-_./](\d{1,2})', cleaned)
    if m:
        d, mth = int(m.group(1)), int(m.group(2))
        try:
            return datetime.date(y_ref, mth, d)
        except ValueError:
            pass

    return None


def parse_number(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    if isinstance(val, str):
        s = val.replace(',', '').replace(' ', '').replace('$', '').strip()
        try:
            return float(s)
        except ValueError:
            return 0.0
    return 0.0


def extract_report_date(report_path, wb_perf, ref_year=None):
    d = parse_date_from_string(report_path, ref_year)
    if d:
        return d
    if wb_perf.sheetnames:
        d = parse_date_from_string(wb_perf.sheetnames[0], ref_year)
        if d:
            return d
    return None


def select_report_sheet(wb_perf, report_date, ref_year=None):
    """Pick the worksheet that actually matches report_date, instead of
    blindly using the first sheet.

    Real DPR exports from this factory's system are often *rolling-window*
    files that bundle 2-3 trailing dates in one workbook (e.g. a "05-Sep"
    export containing sheets '03-9-2026', '04-9-2026', '5-9-2026'). Sheet
    names also vary in zero-padding and sometimes carry a stray " (2)" suffix
    from being re-saved. Blindly taking worksheets[0] silently grabs a STALE,
    already-processed date instead of the new one.
    """
    for ws in wb_perf.worksheets:
        d = parse_date_from_string(ws.title, ref_year)
        if d == report_date:
            return ws, True

    # No sheet name matched the target date at all. These exports always
    # append the newest date last, so the last sheet is the best fallback --
    # far better than the first sheet, which is guaranteed to be old data.
    return wb_perf.worksheets[-1], False


def find_report_columns(ws_perf):
    rows = list(ws_perf.iter_rows(values_only=False))
    if not rows:
        return None, None, None, None, 0

    max_scan = min(10, len(rows))

    style_col = None
    wash_on_date_col = None
    pack_on_date_col = None
    po_col = None
    data_start_row = 1

    header_matrix = []
    for r_idx in range(max_scan):
        row_vals = [str(cell.value).strip() if cell and cell.value is not None else "" for cell in rows[r_idx]]
        header_matrix.append(row_vals)

    num_cols = max(len(r) for r in header_matrix) if header_matrix else 0

    for c in range(num_cols):
        for r in range(max_scan):
            val = header_matrix[r][c].upper()
            if val in ("STYLE", "STYLE NO", "STYLE NO.", "STYLE_NO", "STYLE NAME", "STYLENO") or (
                "STYLE" in val and "BUYER" not in val and "CUSTOMER" not in val and "LINE" not in val
            ):
                style_col = c
                break
        if style_col is not None:
            break

    for c in range(num_cols):
        for r in range(max_scan):
            val = header_matrix[r][c].upper().replace(" ", "").replace("_", "")
            if val in ("PO", "PONO", "BUYERPONO", "ORDERNO", "PONUMBER", "BUYERPO") or (
                "PONO" in val and "STYLE" not in val
            ):
                po_col = c
                break
        if po_col is not None:
            break

    # Identify Section Headers explicitly
    wash_sec_start = None
    pack_sec_start = None

    for r in range(max_scan):
        for c in range(num_cols):
            if c < len(header_matrix[r]):
                raw = header_matrix[r][c].upper()
                clean = raw.replace(" ", "").replace("_", "").replace("-", "")

                is_wash_recd = (
                    (("WASH" in clean or "W/REC" in clean) and any(k in clean for k in ("RECD", "REC", "RECEIVE", "RECEIVED")) and "SENT" not in clean)
                    or ("WASHING-RECD" in raw or "WASHING RECD" in raw or "WASH RECD" in raw or "W/REC" in raw)
                ) and "SENT" not in clean

                if is_wash_recd and wash_sec_start is None:
                    wash_sec_start = c

                is_packing = ("PACK" in clean or "PACKING" in clean or "PACKED" in clean) and "UNPACK" not in clean

                if is_packing and pack_sec_start is None:
                    pack_sec_start = c

    top_header_cols = set()
    for r in range(min(3, max_scan)):
        for c in range(num_cols):
            if c < len(header_matrix[r]) and header_matrix[r][c]:
                top_header_cols.add(c)
    sorted_top_cols = sorted(list(top_header_cols))

    def get_section_col_range(start_c):
        next_cols = [c for c in sorted_top_cols if c > start_c]
        end_c = (next_cols[0] - 1) if next_cols else (start_c + 3)
        return start_c, max(start_c, end_c)

    if wash_sec_start is not None:
        w_min, w_max = get_section_col_range(wash_sec_start)
        for c in range(w_min, min(w_max + 1, num_cols)):
            for r in range(max_scan):
                if c < len(header_matrix[r]):
                    cv = header_matrix[r][c].upper().replace(" ", "").replace("_", "").replace("-", "")
                    if cv in ("ONDATE", "TODAY", "ON", "DAILY"):
                        wash_on_date_col = c
                        break
            if wash_on_date_col is not None:
                break

    if pack_sec_start is not None:
        p_min, p_max = get_section_col_range(pack_sec_start)
        for c in range(p_min, min(p_max + 1, num_cols)):
            for r in range(max_scan):
                if c < len(header_matrix[r]):
                    cv = header_matrix[r][c].upper().replace(" ", "").replace("_", "").replace("-", "")
                    if cv in ("ONDATE", "TODAY", "ON", "DAILY"):
                        pack_on_date_col = c
                        break
            if pack_on_date_col is not None:
                break

    for r in range(max_scan):
        for c in range(num_cols):
            val = header_matrix[r][c].upper().replace(" ", "").replace("_", "")
            if "ONDATE" in val or val == "STYLE":
                data_start_row = max(data_start_row, r + 2)

    return style_col, wash_on_date_col, pack_on_date_col, po_col, data_start_row



IS_NOISE_EXACT = {
    "LINE-1", "LINE-2", "LINE-3", "LINE-4", "LINE-5", "LINE-6", "LINE-7", "LINE-8", "LINE-9", "LINE-10",
    "LINE-11", "LINE-12", "LINE-13", "LINE-13,5", "LINE-14", "LINE-15",
    "ENZYME+SOAPING", "NO WASH", "ENZYME WASH", "LIGHT BLEACH WASH", "HEAVY BLEACH WASH", "NORMAL WASH",
    "TOTAL", "GRAND TOTAL", "SUM", "STYLE", "STYLE NO", "STYLE NO.", "SL NO", "PO NO", "COLOR", "RECIPE"
}

NOISE_KEYWORDS = (
    "WASH", "ENZYME", "BLEACH", "TINT", "SOAPING", "DETERGENT", "RECIPE",
    "SPRAY", "WHISKER", "SANDING", "GRINDING", "DESTROY", "SCRAPING",
)

REAL_STYLE_START = re.compile(r"^[A-Z]{1,4}\d{4}[A-Z0-9]")


def is_noise_style(style_str):
    if not style_str:
        return True
    s = str(style_str).strip()
    u = s.upper()
    if u in IS_NOISE_EXACT:
        return True
    if u.startswith("LINE-") or u.startswith("LINE ") or u.startswith("RECIPE"):
        return True
    if u in ("DATE", "SL", "PO", "QUANTITY", "REMARKS"):
        return True
    if ("+" in s or " " in s) and any(k in u for k in NOISE_KEYWORDS):
        # A real style code with a description after it (e.g. "S2754MTS059 DENIM WASH SHIRT")
        # is a style, not a wash note.
        if REAL_STYLE_START.match(u):
            return False
        return True
    return False


def is_summary_row(row_cells, style_candidate=None):
    if style_candidate:
        sc = style_candidate.strip().upper()
        tokens = set(re.split(r'[\s_:\-]+', sc))
        if any(t in ("TOTAL", "SUBTOTAL", "GRANDTOTAL", "SUM", "TOTALS") for t in tokens):
            return True

    for cell in row_cells:
        if cell is None:
            continue
        c_str = str(cell).strip().upper()
        if c_str in ("TOTAL", "SUBTOTAL", "GRAND TOTAL", "SUM", "TOTALS"):
            return True
        tokens = set(re.split(r'[\s_:\-]+', c_str))
        if "SUBTOTAL" in tokens or "GRANDTOTAL" in tokens:
            return True
        if "TOTAL" in tokens and "STYLE" not in tokens and "NO" not in tokens:
            return True

    return False


def get_sheet_date(ws, report_file_date, ref_year=None):
    d = parse_date_from_string(ws.title, ref_year)
    if d:
        return d

    for row in list(ws.iter_rows(max_row=10, values_only=True)):
        for cell in row:
            if cell is not None:
                if isinstance(cell, datetime.datetime):
                    return cell.date()
                if isinstance(cell, datetime.date):
                    return cell
                sd = parse_date_from_string(str(cell), ref_year)
                if sd:
                    return sd

    return report_file_date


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


def normalize_item_number(value):
    if value is None:
        return None
    item = str(value).strip().upper()
    return item if re.fullmatch(r"[A-Z]{2}\d{2}", item) else None


def normalize_unit1_item_number(value):
    if value is None:
        return None
    item = re.sub(r"[\s\-_]+", "", str(value).replace("\u00a0", " ").strip().upper())
    return item if re.fullmatch(r"[A-Z]{2}\d{2}", item) else None


def split_item_numbers(value, unit1_style_matching=False):
    if value is None or not str(value).strip():
        return []
    if not unit1_style_matching:
        item = normalize_item_number(value)
        return [item] if item else []
    items = []
    for part in re.split(r"[&,/]", str(value)):
        item = normalize_unit1_item_number(part)
        if item and item not in items:
            items.append(item)
    return items


def normalize_style_name(value):
    return re.sub(r"[^A-Z0-9]", "", str(value or "").upper())


UNIT1_SEASON_SUFFIX = re.compile(
    r"[-_\s./]+(?:SPRING[-_\s./]*SUMMER|FALL[-_\s./]*WINTER|AUTUMN[-_\s./]*WINTER|"
    r"S/?S|F/?W|SS|FW|AW|SP|SU)[-_\s./']*\d{2,4}$",
    re.IGNORECASE,
)
UNIT1_STYLE_IDENTIFIER = re.compile(r"^[A-Z]{1,5}\d{3,}[A-Z0-9]*$")
UNIT1_STYLE_PREFIX = re.compile(r"^[A-Z]{1,5}\d{3,}")
UNIT1_STYLE_CORE = re.compile(r"^([A-Z]{1,5}\d{4}(?:[A-Z]{1,3})?\d{2,4}[A-Z]?)")


def _unit1_strip_season(value):
    return UNIT1_SEASON_SUFFIX.sub("", str(value or "").strip()).strip()


def _unit1_sheet_style_parts(sheet_name):
    parts = str(sheet_name or "").split("&")
    style_parts = []
    for part in parts:
        value = _unit1_strip_season(part)
        value = re.sub(r"[-_\s]*(?:JACKET|PANT)$", "", value, flags=re.IGNORECASE).strip()
        value = _unit1_strip_season(value)
        value = re.sub(r"[-_\s]*SET$", "", value, flags=re.IGNORECASE).strip()
        value = _unit1_strip_season(value)
        normalized = normalize_style_name(value)
        if UNIT1_STYLE_IDENTIFIER.fullmatch(normalized):
            style_parts.append(normalized)
        core_match = UNIT1_STYLE_CORE.match(normalized)
        if core_match:
            core = core_match.group(1)
            description = normalized[len(core):]
            if core != normalized and re.fullmatch(r"[A-Z]{3,}[A-Z0-9]*", description):
                style_parts.append(core)
    return list(dict.fromkeys(style_parts))


def _unit1_source_style(value):
    source = _unit1_strip_season(value)
    source = re.sub(r"[-_\s]*SET$", "", source, flags=re.IGNORECASE).strip()
    return _unit1_strip_season(source)


def unit1_style_sheets(sheet_names, dpr_style):
    """Resolve a complete base style from workbook sheet names, allowing descriptions."""
    source = _unit1_source_style(dpr_style)
    normalized_source = normalize_style_name(source)
    if not normalized_source:
        return []

    candidates = []
    for sheet_name in sheet_names:
        for style_key in _unit1_sheet_style_parts(sheet_name):
            if normalized_source.startswith(style_key):
                candidates.append((style_key, sheet_name))

    exact = [sheet for style_key, sheet in candidates if style_key == normalized_source]
    if exact:
        return list(dict.fromkeys(exact))

    def has_separator_after(raw_value, alphanumeric_count):
        positions = [index for index, char in enumerate(raw_value) if char.isalnum()]
        if len(positions) <= alphanumeric_count:
            return False
        return positions[alphanumeric_count] > positions[alphanumeric_count - 1] + 1

    separated = [
        (style_key, sheet)
        for style_key, sheet in candidates
        if has_separator_after(source, len(style_key))
    ]
    if separated:
        longest = max(len(style_key) for style_key, _ in separated)
        return list(dict.fromkeys(
            sheet for style_key, sheet in separated if len(style_key) == longest
        ))

    described = []
    for style_key, sheet in candidates:
        remainder = normalized_source[len(style_key):]
        if re.fullmatch(r"[A-Z]{3,}[A-Z0-9]*", remainder) and not re.match(
            r"^[A-Z]{1,5}\d{2,}", remainder
        ):
            described.append((style_key, sheet))
    if not described:
        return []

    longest = max(len(style_key) for style_key, _ in described)
    return list(dict.fromkeys(
        sheet for style_key, sheet in described if len(style_key) == longest
    ))


def unit1_style_not_found_reason(dpr_style):
    normalized = normalize_style_name(_unit1_source_style(dpr_style))
    if UNIT1_STYLE_PREFIX.match(normalized):
        return "Style not found in the base workbook."
    return "Style name could not be matched."


def parse_quantity(value):
    if value is None or (isinstance(value, str) and not value.strip()):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
        return number if math.isfinite(number) else None
    if isinstance(value, str):
        cleaned = value.replace(",", "").replace(" ", "").replace("$", "").strip()
        try:
            number = float(cleaned)
            return number if math.isfinite(number) else None
        except ValueError:
            return None
    return None


def styles_are_compatible(sheet_name, dpr_style):
    def base_code(style_name, suffixes):
        value = str(style_name or "").strip().upper()
        for suffix in suffixes:
            if value.endswith(suffix):
                value = value[:-len(suffix)]
                break
        return normalize_style_name(value)

    sheet_base = base_code(sheet_name, ("-JACKET", "-PANT", "_JACKET", "_PANT"))
    report_base = base_code(dpr_style, ("-SET", "_SET"))
    return bool(sheet_base and report_base and (
        sheet_base == report_base
        or sheet_base.startswith(report_base)
        or report_base.startswith(sheet_base)
    ))


DESC_AFTER_LETTER = re.compile(r"^[A-Z](DENIM|TRACK|LOOSE|REGULAR|JORT|MENS|WOMENS|PANT|SHIRT|JACKET|TEE|SHORT)")


def and_sheet_parts(sheet_name):
    """'S2525W123 & S2525W123B' -> ['S2525W123', 'S2525W123B'] (normalized); [] for normal sheets."""
    if "&" not in str(sheet_name):
        return []
    return [normalize_style_name(p) for p in str(sheet_name).split("&") if normalize_style_name(p)]


def and_sheet_matches(sheet_name, dpr_style):
    """True when the DPR style equals one part of an 'A & B' sheet (description allowed after it).
    The longest part that fits wins, so 'S2525W123B' is not swallowed by part 'S2525W123'."""
    parts = and_sheet_parts(sheet_name)
    if not parts:
        return False
    d = normalize_style_name(re.sub(r"[-_]SET$", "", str(dpr_style or "").strip().upper()))
    fits = [p for p in parts if d.startswith(p) and not DESC_AFTER_LETTER.match(d[len(p):])]
    if not fits:
        return False
    best = max(fits, key=len)
    # another part that is longer and also a prefix of d would have been chosen above
    return True


def pick_style_sheet(sheet_names, dpr_style):
    """Style-name backup. Returns (sheet_or_None, ambiguous_bool).
    One candidate -> same behaviour as before. Several -> exact match, else longest prefix
    (with a guard so 'S2754MTS062' never takes 'S2754MTS062ADENIMJORTS'); still unclear -> ambiguous."""
    candidates = []
    for name in sheet_names:
        if "&" in name:
            if and_sheet_matches(name, dpr_style):
                candidates.append(name)
        elif styles_are_compatible(name, dpr_style):
            candidates.append(name)

    d = normalize_style_name(re.sub(r"[-_]SET$", "", str(dpr_style or "").strip().upper()))

    if len(candidates) == 1:
        only = candidates[0]
        if "&" not in only:
            n = normalize_style_name(re.sub(r"[-_](JACKET|PANT)$", "", only.strip().upper()))
            # DPR style is "<sheet><letter><description>": the real style is sheet+letter,
            # which has no sheet here -> do not write into the shorter sheet.
            if n and d.startswith(n) and DESC_AFTER_LETTER.match(d[len(n):]):
                return None, True
        return only, False
    if not candidates:
        return None, False

    def sheet_norm(name):
        return normalize_style_name(re.sub(r"[-_](JACKET|PANT)$", "", name.strip().upper()))

    exact = [c for c in candidates if sheet_norm(c) == d]
    if len(exact) == 1:
        return exact[0], False

    scored = []
    for c in candidates:
        if "&" in c:
            parts = [p for p in and_sheet_parts(c) if d.startswith(p)]
            n = max(parts, key=len) if parts else ""
        else:
            n = sheet_norm(c)
            if not d.startswith(n):
                continue
        if not n or DESC_AFTER_LETTER.match(d[len(n):]):
            continue
        scored.append((len(n), c))
    if not scored:
        return None, True
    scored.sort(reverse=True)
    if len(scored) > 1 and scored[0][0] == scored[1][0]:
        return None, True
    return scored[0][1], False


def finish_block(block, date, blocks_by_date):
    if block and block["rows"]:
        blocks_by_date[date].append(block)


def main():
    if len(sys.argv) < 3:
        fail("Usage: fill_wash_pack.py <generated_workbook.xlsx> <wash_pack_report.xlsx> <output.xlsx> [--unit1-style-matching]")

    workbook_path = sys.argv[1]
    report_path = sys.argv[2]
    out_path = sys.argv[3] if len(sys.argv) >= 4 else "output.xlsx"
    unit1_style_matching = "--unit1-style-matching" in sys.argv[4:]

    try:
        wb = openpyxl.load_workbook(workbook_path)
    except Exception as e:
        fail(f"Could not open the generated workbook: {e}")

    ref_year = None
    for ws in wb.worksheets:
        for r in range(4, min(15, ws.max_row + 1)):
            v = ws.cell(row=r, column=3).value
            if v and hasattr(v, "year"):
                ref_year = v.year
                break
        if ref_year:
            break

    try:
        wb_perf = load_excel_workbook(report_path, data_only=True)
    except Exception as e:
        fail(f"Could not open the wash & pack report: {e}")

    report_file_date = parse_date_from_string(report_path, ref_year)

    sheet_names = wb.sheetnames
    sheets_by_item = defaultdict(list)
    items_by_sheet = {}
    sheet_has_empty_item = {}
    paired_set_sheets = []
    for sheet_name in sheet_names:
        raw_sheet_item = wb[sheet_name].cell(row=4, column=2).value
        items = split_item_numbers(raw_sheet_item, unit1_style_matching)
        items_by_sheet[sheet_name] = items
        sheet_has_empty_item[sheet_name] = raw_sheet_item is None or not str(raw_sheet_item).strip()
        for item in items:
            if sheet_name not in sheets_by_item[item]:
                sheets_by_item[item].append(sheet_name)
        if sheet_name.endswith("-Jacket"):
            base = sheet_name[:-len("-Jacket")]
            pant_sheet = f"{base}-Pant"
            if pant_sheet in sheet_names:
                paired_set_sheets.append((base, sheet_name, pant_sheet))

    blocks_by_date = defaultdict(list)
    skipped_rows_by_date = defaultdict(int)
    processed_sheets_info = []
    report_dates = set()

    for ws_perf in wb_perf.worksheets:
        sheet_date = get_sheet_date(ws_perf, report_file_date, ref_year)
        if not sheet_date:
            continue

        _, _, _, po_col, data_start_row = find_report_columns(ws_perf)
        po_col = po_col if po_col is not None else 0
        style_col, item_col, wash_col, pack_col = 1, 2, 20, 29

        report_dates.add(sheet_date)
        styles_detected = set()
        wash_values_count = 0
        pack_values_count = 0
        perf_rows = list(ws_perf.iter_rows(values_only=True))
        current_style = None
        current_item = None
        active_block = None

        def finish_active_block():
            nonlocal active_block
            finish_block(active_block, sheet_date, blocks_by_date)
            active_block = None

        for r_idx in range(data_start_row - 1, len(perf_rows)):
            r = perf_rows[r_idx]
            if not r or not any(value is not None and str(value).strip() for value in r):
                continue

            po_value = r[po_col] if len(r) > po_col else None
            po_text = str(po_value).strip().upper() if po_value is not None else ""
            if po_text == "ADIDAS":
                skipped_rows_by_date[sheet_date] += 1
                continue

            raw_style = r[style_col] if len(r) > style_col else None
            style_candidate = str(raw_style).strip() if raw_style is not None and str(raw_style).strip() else None
            item_value = r[item_col] if len(r) > item_col else None
            item_candidate = (
                normalize_unit1_item_number(item_value)
                if unit1_style_matching else normalize_item_number(item_value)
            )
            has_summary_label = is_summary_row(r, style_candidate)

            next_style = current_style
            if style_candidate is not None and not has_summary_label:
                if not is_noise_style(style_candidate):
                    next_style = style_candidate

            style_changed = next_style != current_style
            next_item = (
                item_candidate or (
                    None if unit1_style_matching and style_changed else current_item
                )
            ) if not has_summary_label else current_item
            if active_block and (next_style != current_style or next_item != current_item):
                finish_active_block()
            current_style = next_style
            current_item = next_item

            wash_raw = r[wash_col] if len(r) > wash_col else None
            pack_raw = r[pack_col] if len(r) > pack_col else None
            has_subtotal_values = (
                wash_raw is not None and str(wash_raw).strip() != ""
            ) or (
                pack_raw is not None and str(pack_raw).strip() != ""
            )
            if not po_text:
                if active_block and (has_subtotal_values or has_summary_label):
                    active_block["hasSubtotal"] = True
                    active_block["dprWashSubtotal"] = parse_number(wash_raw)
                    active_block["dprPackSubtotal"] = parse_number(pack_raw)
                    finish_active_block()
                    if unit1_style_matching:
                        current_item = None
                skipped_rows_by_date[sheet_date] += 1
                continue

            if has_summary_label or current_style is None:
                skipped_rows_by_date[sheet_date] += 1
                continue

            w_val = parse_number(wash_raw)
            p_val = parse_number(pack_raw)
            if active_block is None:
                active_block = {
                    "date": str(sheet_date),
                    "style": current_style,
                    "item": current_item,
                    "wash": 0.0,
                    "pack": 0.0,
                    "rows": 0,
                    "washQuantityPresent": False,
                    "packQuantityPresent": False,
                    "washQuantityInvalid": False,
                    "packQuantityInvalid": False,
                    "hasSubtotal": False,
                    "dprWashSubtotal": None,
                    "dprPackSubtotal": None,
                }

            wash_quantity = parse_quantity(wash_raw)
            pack_quantity = parse_quantity(pack_raw)
            if unit1_style_matching:
                w_val = wash_quantity if wash_quantity is not None else 0.0
                p_val = pack_quantity if pack_quantity is not None else 0.0
            if wash_quantity is not None:
                active_block["washQuantityPresent"] = True
            elif wash_raw is not None and str(wash_raw).strip():
                active_block["washQuantityInvalid"] = True
            if pack_quantity is not None:
                active_block["packQuantityPresent"] = True
            elif pack_raw is not None and str(pack_raw).strip():
                active_block["packQuantityInvalid"] = True

            active_block["wash"] += w_val
            active_block["pack"] += p_val
            active_block["rows"] += 1
            if current_item:
                styles_detected.add(current_item)

            if w_val > 0:
                wash_values_count += 1
            if p_val > 0:
                pack_values_count += 1

        finish_active_block()

        def col_letter(idx):
            return openpyxl.utils.get_column_letter(idx + 1) if idx is not None else "N/A"

        info = {
            "sheetTitle": ws_perf.title,
            "detectedDate": str(sheet_date),
            "styleCol": col_letter(style_col),
            "washCol": col_letter(wash_col),
            "packCol": col_letter(pack_col),
            "stylesDetected": len(styles_detected),
            "washValuesFound": wash_values_count,
            "packValuesFound": pack_values_count,
            "skippedRows": skipped_rows_by_date[sheet_date]
        }
        processed_sheets_info.append(info)

        print(f"Sheet: {ws_perf.title}", file=sys.stderr)
        print(f"  Detected date: {sheet_date}", file=sys.stderr)
        print(f"  Style column: {col_letter(style_col)}", file=sys.stderr)
        print(f"  Wash ON DATE column: {col_letter(wash_col)}", file=sys.stderr)
        print(f"  Pack ON DATE column: {col_letter(pack_col)}", file=sys.stderr)
        print(f"  Styles detected: {len(styles_detected)}", file=sys.stderr)
        print(f"  Wash values found: {wash_values_count}", file=sys.stderr)
        print(f"  Pack values found: {pack_values_count}", file=sys.stderr)
        print(f"  Skipped rows: {skipped_rows_by_date[sheet_date]}", file=sys.stderr)

    if not processed_sheets_info:
        fail("No valid DPR sheets found in Wash & Pack report.")

    wash_actuals = defaultdict(float)
    pack_actuals = defaultdict(float)
    matched_sheets_by_date = defaultdict(set)
    ambiguous_sheets_by_date = defaultdict(set)
    updated_processes_by_date = defaultdict(set)
    seen_style_sheets_by_date = defaultdict(set)
    seen_items_by_date = defaultdict(set)
    captured = []
    ignored = []
    subtotal_checks = []
    unmatched_styles_by_date = defaultdict(set)
    source_styles = set()
    matched_source_styles = set()
    style_name_backup_sheets = set()
    updated_item_rows = set()
    unmatched_style_details = {}

    def add_unmatched_detail(block, process, reason, instruction):
        key = (block["date"], process, normalize_style_name(block["style"]))
        detail = unmatched_style_details.setdefault(key, {
            "style": block["style"],
            "date": block["date"],
            "process": process,
            "reasons": [],
            "instructions": [],
            "itemNumbers": [],
        })
        if reason not in detail["reasons"]:
            detail["reasons"].append(reason)
        if instruction not in detail["instructions"]:
            detail["instructions"].append(instruction)
        if block["item"] and block["item"] not in detail["itemNumbers"]:
            detail["itemNumbers"].append(block["item"])

    def add_block_failure(block, reason, instruction):
        add_unmatched_detail(block, "Washing", reason, instruction)
        add_unmatched_detail(block, "Packing", reason, instruction)

    def record_quantity_failures(block):
        quantity_reason = "Invalid or missing quantity."
        instruction = "Verify the reported quantity in the source Excel file."
        for process, invalid_key in (
            ("Washing", "washQuantityInvalid"),
            ("Packing", "packQuantityInvalid"),
        ):
            if block[invalid_key]:
                add_unmatched_detail(block, process, quantity_reason, instruction)

    def display_number(value):
        return int(value) if float(value).is_integer() else value

    def set_pair_matches(pair_base, dpr_style):
        if unit1_style_matching:
            return bool(unit1_style_sheets([pair_base], dpr_style))
        return (
            styles_are_compatible(pair_base, dpr_style)
            or styles_are_compatible(pair_base + "-SET", dpr_style)
            or styles_are_compatible(pair_base.replace("_SET", "").replace("-SET", ""), dpr_style)
        )

    def add_subtotal_check(block, sheet_name):
        if not block["hasSubtotal"]:
            return
        wash_difference = block["dprWashSubtotal"] - block["wash"]
        pack_difference = block["dprPackSubtotal"] - block["pack"]
        subtotal_checks.append({
            "date": block["date"],
            "dprStyle": block["style"],
            "item": block["item"],
            "sheet": sheet_name,
            "wash": {
                "ourSum": display_number(block["wash"]),
                "dprSubtotal": display_number(block["dprWashSubtotal"]),
                "difference": display_number(wash_difference),
                "passed": wash_difference == 0,
            },
            "pack": {
                "ourSum": display_number(block["pack"]),
                "dprSubtotal": display_number(block["dprPackSubtotal"]),
                "difference": display_number(pack_difference),
                "passed": pack_difference == 0,
            },
        })

    for sheet_date, date_blocks in blocks_by_date.items():
        for block in date_blocks:
            if unit1_style_matching:
                add_subtotal_check(block, None)
            item = block["item"]
            source_styles.add(normalize_style_name(block["style"]))
            if item:
                seen_items_by_date[sheet_date].add(item)

            target_sheets = []
            matched_by = None
            split_set = False
            matching_sheets = sheets_by_item.get(item, []) if item else []

            if unit1_style_matching:
                if item and len(matching_sheets) > 1:
                    ambiguous_sheets_by_date[sheet_date].update(matching_sheets)
                    ignored.append({
                        "date": block["date"], "dprStyle": block["style"], "item": item,
                        "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                        "reason": "Two sheets share this item, not written",
                    })
                    unmatched_styles_by_date[block["date"]].add(block["style"])
                    continue
                if item and len(matching_sheets) == 1:
                    target_sheets = matching_sheets
                    matched_by = "by item number"
                elif item:
                    ignored.append({
                        "date": block["date"], "dprStyle": block["style"], "item": item,
                        "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                        "reason": "No sheet in your workbook for this item",
                    })
                    unmatched_styles_by_date[block["date"]].add(block["style"])
                    continue
                else:
                    style_candidates = [
                        name for name in unit1_style_sheets(sheet_names, block["style"])
                        if sheet_has_empty_item[name]
                    ]
                    seen_style_sheets_by_date[sheet_date].update(style_candidates)
                    if len(style_candidates) == 1:
                        target_sheets = style_candidates
                        matched_by = "by style name, backup"
                    else:
                        matching_pairs = [
                            pair for pair in paired_set_sheets
                            if sheet_has_empty_item[pair[1]]
                            and sheet_has_empty_item[pair[2]]
                            and set_pair_matches(pair[0], block["style"])
                        ]
                        if len(matching_pairs) == 1:
                            pair_base, jacket_sheet, pant_sheet = matching_pairs[0]
                            same_style_blocks = [
                                other for other in date_blocks
                                if not other["item"] and set_pair_matches(pair_base, other["style"])
                            ]
                            if len(same_style_blocks) == 1:
                                target_sheets = [jacket_sheet, pant_sheet]
                                matched_by = "by style name, backup"
                                split_set = True
                    if not target_sheets:
                        ignored.append({
                            "date": block["date"], "dprStyle": block["style"], "item": item,
                            "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                            "reason": "Ambiguous style match, not written" if style_candidates
                            else "No matching sheet in your workbook",
                        })
                        unmatched_styles_by_date[block["date"]].add(block["style"])
                        continue

                if matched_by == "by style name, backup":
                    style_name_backup_sheets.update(target_sheets)
                matched_source_styles.add(normalize_style_name(block["style"]))

            if not unit1_style_matching and len(matching_sheets) > 1:
                ignored.append({
                    "date": block["date"], "dprStyle": block["style"], "item": item,
                    "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                    "reason": "Two sheets share this item, not written",
                })
                unmatched_styles_by_date[block["date"]].add(block["style"])
                continue

            if not unit1_style_matching and len(matching_sheets) == 1:
                candidate_sheet = matching_sheets[0]
                if block["style"] and not styles_are_compatible(candidate_sheet, block["style"]):
                    ignored.append({
                        "date": block["date"], "dprStyle": block["style"], "item": item,
                        "sheet": candidate_sheet,
                        "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                        "reason": "Item matched but style name differs, not written",
                    })
                    unmatched_styles_by_date[block["date"]].add(block["style"])
                    continue
                target_sheets = [candidate_sheet]
                matched_by = "by item number"
            elif not unit1_style_matching:
                picked_sheet, style_ambiguous = pick_style_sheet(sheet_names, block["style"])
                if picked_sheet:
                    target_sheets = [picked_sheet]
                    matched_by = "by style name, backup"
                elif style_ambiguous:
                    ignored.append({
                        "date": block["date"], "dprStyle": block["style"], "item": item,
                        "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                        "reason": "Ambiguous style match, not written",
                    })
                    unmatched_styles_by_date[block["date"]].add(block["style"])
                    continue

            if not unit1_style_matching and not target_sheets and not item:
                matching_pairs = [
                    pair for pair in paired_set_sheets
                    if set_pair_matches(pair[0], block["style"])
                ]
                if len(matching_pairs) == 1:
                    pair_base, jacket_sheet, pant_sheet = matching_pairs[0]
                    same_style_blocks = [
                        other for other in date_blocks
                        if not other["item"] and set_pair_matches(pair_base, other["style"])
                    ]
                    if len(same_style_blocks) == 1:
                        target_sheets = [jacket_sheet, pant_sheet]
                        matched_by = "by style name, backup"
                        split_set = True

            if not target_sheets:
                ignored.append({
                    "date": block["date"], "dprStyle": block["style"], "item": item,
                    "washQty": display_number(block["wash"]), "packQty": display_number(block["pack"]),
                    "reason": "No sheet in your workbook for this item" if item
                    else "No matching sheet in your workbook",
                })
                unmatched_styles_by_date[block["date"]].add(block["style"])
                continue

            if split_set:
                jacket_wash = round(block["wash"] / 2)
                jacket_pack = round(block["pack"] / 2)
                target_values = [
                    (target_sheets[0], jacket_wash, jacket_pack),
                    (target_sheets[1], block["wash"] - jacket_wash, block["pack"] - jacket_pack),
                ]
            else:
                target_values = [(target_sheets[0], block["wash"], block["pack"])]

            if block["wash"] == 0 and block["pack"] == 0 and not unit1_style_matching:
                add_subtotal_check(block, ", ".join(target_sheets))
                for target_sheet, _, _ in target_values:
                    matched_sheets_by_date[sheet_date].add(target_sheet)
                    wash_actuals[(sheet_date, target_sheet)] += 0
                    pack_actuals[(sheet_date, target_sheet)] += 0
                ignored.append({
                    "date": block["date"], "dprStyle": block["style"], "item": item,
                    "sheet": ", ".join(target_sheets), "washQty": 0, "packQty": 0,
                    "reason": "Wash and pack both 0 on this date",
                })
                continue

            for target_sheet, target_wash, target_pack in target_values:
                matched_sheets_by_date[sheet_date].add(target_sheet)
                wash_actuals[(sheet_date, target_sheet)] += target_wash
                pack_actuals[(sheet_date, target_sheet)] += target_pack
                if unit1_style_matching:
                    if not block["washQuantityInvalid"]:
                        updated_processes_by_date[(sheet_date, target_sheet)].add("Washing")
                    if not block["packQuantityInvalid"]:
                        updated_processes_by_date[(sheet_date, target_sheet)].add("Packing")
                captured.append({
                    "date": block["date"],
                    "dprStyle": block["style"],
                    "item": item,
                    "sheet": target_sheet,
                    "washQty": display_number(target_wash),
                    "packQty": display_number(target_pack),
                    "matchedBy": matched_by,
                })
            if unit1_style_matching:
                record_quantity_failures(block)

    sheets_not_in_dpr = []
    for sheet_date in report_dates:
        for sheet_name in sheet_names:
            items = items_by_sheet[sheet_name]
            if sheet_name in matched_sheets_by_date[sheet_date]:
                continue
            if unit1_style_matching and sheet_name in seen_style_sheets_by_date[sheet_date]:
                continue
            if items and any(item in seen_items_by_date[sheet_date] for item in items):
                continue
            if unit1_style_matching and not items:
                continue
            sheets_not_in_dpr.append({
                "date": str(sheet_date),
                "sheet": sheet_name,
                "item": ", ".join(items) if items else None,
                "items": items,
            })

    if unit1_style_matching:
        for missing in sheets_not_in_dpr:
            missing_block = {
                "date": missing["date"],
                "style": missing["sheet"],
                "item": missing["item"],
            }
            for process in ("Washing", "Packing"):
                add_unmatched_detail(
                    missing_block,
                    process,
                    "No DPR record found.",
                    f"Check the {process.lower()} report for that date.",
                )

    captured_grouped = {}
    for capture in captured:
        key = (capture["date"], capture["sheet"], capture["matchedBy"])
        group = captured_grouped.setdefault(key, {
            "date": capture["date"],
            "sheet": capture["sheet"],
            "items": {},
            "washQty": 0,
            "packQty": 0,
            "matchedBy": capture["matchedBy"],
        })
        item_key = capture["item"] or capture["dprStyle"]
        item_totals = group["items"].setdefault(item_key, {"item": item_key, "washQty": 0, "packQty": 0})
        item_totals["washQty"] += capture["washQty"]
        item_totals["packQty"] += capture["packQty"]
        group["washQty"] += capture["washQty"]
        group["packQty"] += capture["packQty"]
    captured_summary = []
    for group in captured_grouped.values():
        group["items"] = list(group["items"].values())
        group["item"] = ", ".join(item["item"] for item in group["items"])
        captured_summary.append(group)

    captured_by_date = defaultdict(list)
    ignored_by_date = defaultdict(list)
    not_in_dpr_by_date = defaultdict(list)
    subtotal_by_date = defaultdict(list)
    for item in captured_summary:
        captured_by_date[item["date"]].append(item)
    for item in ignored:
        ignored_by_date[item["date"]].append(item)
    for item in sheets_not_in_dpr:
        not_in_dpr_by_date[item["date"]].append(item)
    for item in subtotal_checks:
        subtotal_by_date[item["date"]].append(item)

    dates_summary = []
    for report_date in sorted(report_dates):
        date_key = str(report_date)
        dates_summary.append({
            "date": date_key,
            "captured": captured_by_date[date_key],
            "ignored": ignored_by_date[date_key],
            "notInDpr": not_in_dpr_by_date[date_key],
            "skippedRows": skipped_rows_by_date[report_date],
            "subtotalChecks": subtotal_by_date[date_key],
        })

    sheets_updated = 0
    cells_filled = 0
    washing_cells_updated = 0
    packing_cells_updated = 0
    date_update_totals = defaultdict(lambda: {
        "washingCellsUpdated": 0,
        "packingCellsUpdated": 0,
        "washingQuantityTotal": 0.0,
        "packingQuantityTotal": 0.0,
    })
    center_align = Alignment(horizontal='center', vertical='center')

    valid_report_dates = [rd for rd in report_dates if isinstance(rd, datetime.date)]
    max_report_date = max(valid_report_dates) if valid_report_dates else None

    for sheet_name in sheet_names:
        ws = wb[sheet_name]
        touched = False
        last_date_row = 4

        for r in range(4, ws.max_row + 1):
            date_val = ws.cell(row=r, column=3).value
            if date_val is None:
                continue

            last_date_row = r
            parsed_d = parse_date_from_string(date_val, ref_year)
            d = parsed_d if parsed_d is not None else (date_val.date() if hasattr(date_val, "date") else date_val)

            key = (d, sheet_name)
            if unit1_style_matching and d in report_dates:
                w_tot = wash_actuals[key]
                p_tot = pack_actuals[key]
                row_updated = False
                processes = updated_processes_by_date[(d, sheet_name)]
                if (
                    sheet_name not in matched_sheets_by_date[d]
                    and sheet_name not in ambiguous_sheets_by_date[d]
                ):
                    processes = {"Washing", "Packing"}
                if "Washing" in processes:
                    k_cell = ws.cell(row=r, column=11, value=int(w_tot) if w_tot.is_integer() else w_tot)
                    k_cell.alignment = center_align
                    cells_filled += 1
                    washing_cells_updated += 1
                    date_update_totals[str(d)]["washingCellsUpdated"] += 1
                    date_update_totals[str(d)]["washingQuantityTotal"] += w_tot
                    touched = True
                    row_updated = True
                if "Packing" in processes:
                    p_cell = ws.cell(row=r, column=16, value=int(p_tot) if p_tot.is_integer() else p_tot)
                    p_cell.alignment = center_align
                    cells_filled += 1
                    packing_cells_updated += 1
                    date_update_totals[str(d)]["packingCellsUpdated"] += 1
                    date_update_totals[str(d)]["packingQuantityTotal"] += p_tot
                    touched = True
                    row_updated = True
                if row_updated:
                    for item in items_by_sheet.get(sheet_name, []):
                        updated_item_rows.add((d, sheet_name, r, item))
            elif d in report_dates and sheet_name in matched_sheets_by_date[d]:
                w_tot = wash_actuals[key]
                p_tot = pack_actuals[key]
                k_cell = ws.cell(row=r, column=11, value=int(w_tot) if w_tot.is_integer() else w_tot)
                p_cell = ws.cell(row=r, column=16, value=int(p_tot) if p_tot.is_integer() else p_tot)
                k_cell.alignment = center_align
                p_cell.alignment = center_align
                cells_filled += 2
                touched = True
            elif max_report_date and isinstance(d, datetime.date) and d > max_report_date:
                # Date is past the maximum uploaded report date -> clear actuals
                ws.cell(row=r, column=11).value = None
                ws.cell(row=r, column=16).value = None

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

    try:
        wb.save(out_path)
    except Exception as e:
        fail(f"Could not save output file: {e}")

    all_unmatched = sorted(set().union(*unmatched_styles_by_date.values()))
    unmatched_style_details_output = []
    for detail in unmatched_style_details.values():
        unmatched_style_details_output.append({
            "style": detail["style"],
            "date": detail["date"],
            "process": detail["process"],
            "reason": "; ".join(detail["reasons"]),
            "instruction": " ".join(detail["instructions"]),
            "itemNumbers": detail["itemNumbers"],
        })
    unmatched_style_details_output.sort(key=lambda item: (
        item["date"], item["style"], item["process"]
    ))

    date_wise_update_summary = []
    for report_date in sorted(report_dates):
        date_key = str(report_date)
        date_totals = date_update_totals[date_key]
        date_wise_update_summary.append({
            "date": date_key,
            "itemRowsUpdated": sum(1 for row in updated_item_rows if str(row[0]) == date_key),
            "washingCellsUpdated": date_totals["washingCellsUpdated"],
            "packingCellsUpdated": date_totals["packingCellsUpdated"],
            "washingQuantityTotal": display_number(date_totals["washingQuantityTotal"]),
            "packingQuantityTotal": display_number(date_totals["packingQuantityTotal"]),
        })

    unit1_matching_summary = None
    if unit1_style_matching:
        unit1_matching_summary = {
            "totalStylesFound": len(source_styles),
            "totalStylesMatched": len(matched_source_styles),
            "totalStylesNotMatched": len(source_styles - matched_source_styles),
            "totalStylesWithoutDprRecord": len({
                (detail["date"], normalize_style_name(detail["style"]))
                for detail in unmatched_style_details_output
                if detail["reason"] == "No DPR record found."
            }),
            "totalItemRowsUpdated": len(updated_item_rows),
            "washingCellsUpdated": washing_cells_updated,
            "packingCellsUpdated": packing_cells_updated,
            "washingQuantityTotal": display_number(sum(
                item["washingQuantityTotal"] for item in date_wise_update_summary
            )),
            "packingQuantityTotal": display_number(sum(
                item["packingQuantityTotal"] for item in date_wise_update_summary
            )),
            "dateWiseUpdateSummary": date_wise_update_summary,
            "unmatchedStyles": unmatched_style_details_output,
        }

    subtotal_warning_count = sum(
        1 for check in subtotal_checks
        if not check["wash"]["passed"] or not check["pack"]["passed"]
    )
    matching_warning_count = sum(
        1 for item in ignored
        if item["reason"] == "Two sheets share this item, not written"
        or (
            not unit1_style_matching
            and item["reason"] == "Item matched but style name differs, not written"
        )
    )
    unmatched_warning_count = (
        len(unmatched_style_details_output) if unit1_style_matching else 0
    )
    warning_count = (
        subtotal_warning_count + matching_warning_count
        if unit1_style_matching
        else subtotal_warning_count + matching_warning_count + unmatched_warning_count
    )

    print(json.dumps({
        "success": True,
        "processedSheets": processed_sheets_info,
        "sheetsUpdated": sheets_updated,
        "cellsFilled": cells_filled,
        "unmatchedStyles": all_unmatched,
        "captured": captured_summary if unit1_style_matching else captured,
        "ignored": ignored,
        "notInDpr": sheets_not_in_dpr,
        "styleNameBackupSheets": sorted(style_name_backup_sheets) if unit1_style_matching else [],
        "sheetsWithoutUsableItem": sorted(
            name for name, items in items_by_sheet.items() if not items
        ) if unit1_style_matching else [],
        "skippedRows": sum(skipped_rows_by_date.values()),
        "skippedRowsByDate": [
            {"date": str(date), "count": skipped_rows_by_date[date]}
            for date in sorted(report_dates)
        ],
        "subtotalChecks": subtotal_checks,
        "dates": dates_summary,
        "unit1MatchingSummary": unit1_matching_summary,
        "unmatchedStyleDetails": unmatched_style_details_output if unit1_style_matching else [],
        "dateWiseUpdateSummary": date_wise_update_summary if unit1_style_matching else [],
        "warnings": warning_count,
    }))


if __name__ == "__main__":
    main()