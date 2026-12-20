"""Clean a messy CSV or Excel file and build a formatted Excel report.

Usage:
    python report_builder.py sales-sample.csv
    python report_builder.py sales-sample.csv -o monthly-report.xlsx
    python report_builder.py book.xlsx --sheet Orders

Cleaning steps:
    - trims extra spaces in headers and cells
    - drops fully empty rows
    - removes duplicate rows
    - treats NA, N/A, null, none and "-" as missing values
    - unifies date formats (written day first for 05/01/2025 style dates)
    - unifies number formats ("1,250.50", "$450", "EGP 450", "12%",
      "(300)" for negatives, Arabic-Indic digits)
    - unifies casing variants of the same text ("electronics" and
      "Electronics" become one value)

The output workbook has a Summary sheet (cleaning log, column
statistics, and a totals-by-group table with a chart when the data
allows it) and a Clean Data sheet with the cleaned table.

Only openpyxl is needed on top of the standard library.
"""

import argparse
import csv
import re
import sys
from collections import Counter
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

MISSING_TOKENS = {"", "na", "n/a", "null", "none", "-", "--", "nan"}

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%d/%m/%Y",
    "%d-%m-%Y",
    "%d.%m.%Y",
    "%d-%b-%Y",
    "%d %b %Y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%Y-%m-%d %H:%M:%S",
    "%d/%m/%Y %H:%M",
)

# Arabic-Indic digits and separators, common in exported local files.
ARABIC_DIGITS = str.maketrans("٠١٢٣٤٥٦٧٨٩٫٬", "0123456789.,")

CURRENCY_WORDS = ("egp", "usd", "eur", "le", "جنيه", "$", "€", "£")

GREEN = "217346"
LIGHT_GREEN = "E2EFDA"
GREY = "F2F2F2"


# ---------------------------------------------------------------- reading

def read_csv(path):
    with open(path, newline="", encoding="utf-8-sig") as handle:
        sample = handle.read(8192)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        rows = list(csv.reader(handle, dialect))
    return rows


def read_excel(path, sheet=None):
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        worksheet = book[sheet] if sheet else book.active
        return [list(row) for row in worksheet.iter_rows(values_only=True)]
    finally:
        book.close()


def read_input(path, sheet=None):
    suffix = Path(path).suffix.lower()
    if suffix == ".csv":
        return read_csv(path)
    if suffix in (".xlsx", ".xlsm"):
        return read_excel(path, sheet)
    raise ValueError(f"Unsupported file type: {suffix or path}. Use .csv or .xlsx")


# ---------------------------------------------------------------- parsing

def clean_text(value):
    return re.sub(r"\s+", " ", str(value)).strip()


def parse_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = clean_text(value).translate(ARABIC_DIGITS)
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def parse_number(value):
    if isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return value
    text = clean_text(value).translate(ARABIC_DIGITS).lower()
    if not text:
        return None
    percent = text.endswith("%")
    if percent:
        text = text[:-1].strip()
    negative = text.startswith("(") and text.endswith(")")
    if negative:
        text = text[1:-1].strip()
    for word in CURRENCY_WORDS:
        text = text.replace(word, " ")
    text = text.replace(",", "").replace(" ", "")
    if not re.fullmatch(r"[+-]?\d+(\.\d+)?", text):
        return None
    number = float(text)
    if negative:
        number = -number
    if percent:
        number = number / 100
    return int(number) if number == int(number) and not percent else number


# ---------------------------------------------------------------- cleaning

def clean_headers(raw_header, width):
    headers = []
    seen = Counter()
    for index in range(width):
        name = clean_text(raw_header[index]) if index < len(raw_header) else ""
        if not name or name.lower() in MISSING_TOKENS:
            name = f"column_{index + 1}"
        seen[name.lower()] += 1
        if seen[name.lower()] > 1:
            name = f"{name}_{seen[name.lower()]}"
        headers.append(name)
    return headers


def infer_column_type(values):
    """Return 'number', 'date' or 'text' based on the majority of values."""
    present = [v for v in values if v is not None]
    if not present:
        return "text"
    numbers = sum(1 for v in present if parse_number(v) is not None)
    dates = sum(1 for v in present if parse_date(v) is not None)
    # A plain year like 2025 parses as a number, never as a date, so the
    # two counts rarely compete. Require a clear majority either way.
    if dates > len(present) / 2 and dates >= numbers:
        return "date"
    if numbers > len(present) / 2:
        return "number"
    return "text"


def clean_rows(raw_rows):
    if not raw_rows:
        raise ValueError("The file is empty.")
    width = max(len(row) for row in raw_rows)
    headers = clean_headers(raw_rows[0], width)
    body = [list(row) + [None] * (width - len(row)) for row in raw_rows[1:]]

    log = {
        "rows_in": len(body),
        "empty_rows_removed": 0,
        "duplicate_rows_removed": 0,
        "missing_cells": 0,
        "case_variants_unified": 0,
    }

    rows = []
    for row in body:
        cells = []
        for value in row:
            if value is None:
                cells.append(None)
            elif isinstance(value, str):
                text = clean_text(value)
                cells.append(None if text.lower() in MISSING_TOKENS else text)
            else:
                cells.append(value)
        if all(cell is None for cell in cells):
            log["empty_rows_removed"] += 1
        else:
            rows.append(cells)

    # Convert each column to its inferred type. Values that do not parse
    # stay as text so nothing is silently lost.
    types = []
    for col in range(width):
        kind = infer_column_type([row[col] for row in rows])
        types.append(kind)
        if kind == "text":
            continue
        parser = parse_number if kind == "number" else parse_date
        for row in rows:
            if row[col] is not None:
                parsed = parser(row[col])
                if parsed is not None:
                    row[col] = parsed

    # Unify casing variants in text columns, keeping the most common form.
    for col in range(width):
        if types[col] != "text":
            continue
        forms = {}
        for row in rows:
            value = row[col]
            if isinstance(value, str):
                forms.setdefault(value.casefold(), Counter())[value] += 1
        winners = {key: counter.most_common(1)[0][0] for key, counter in forms.items()}
        for row in rows:
            value = row[col]
            if isinstance(value, str) and winners[value.casefold()] != value:
                row[col] = winners[value.casefold()]
                log["case_variants_unified"] += 1

    unique_rows = []
    seen = set()
    for row in rows:
        key = tuple(
            value.casefold() if isinstance(value, str) else value for value in row
        )
        if key in seen:
            log["duplicate_rows_removed"] += 1
        else:
            seen.add(key)
            unique_rows.append(row)

    log["rows_out"] = len(unique_rows)
    log["missing_cells"] = sum(
        1 for row in unique_rows for value in row if value is None
    )
    return headers, types, unique_rows, log


# ---------------------------------------------------------------- statistics

def column_stats(headers, types, rows):
    stats = []
    for col, (header, kind) in enumerate(zip(headers, types)):
        values = [row[col] for row in rows if row[col] is not None]
        entry = {
            "column": header,
            "type": kind,
            "count": len(values),
            "missing": len(rows) - len(values),
        }
        if kind == "number" and "id" in header.lower().split():
            # Summing ID numbers means nothing; count them instead.
            entry["unique"] = len(set(values))
        elif kind == "number":
            numbers = [v for v in values if isinstance(v, (int, float))]
            entry["sum"] = sum(numbers)
            entry["average"] = sum(numbers) / len(numbers) if numbers else None
            entry["min"] = min(numbers) if numbers else None
            entry["max"] = max(numbers) if numbers else None
        elif kind == "date":
            dates = [v for v in values if isinstance(v, date)]
            entry["min"] = min(dates) if dates else None
            entry["max"] = max(dates) if dates else None
            entry["unique"] = len(set(dates))
        else:
            counter = Counter(str(v) for v in values)
            entry["unique"] = len(counter)
            entry["top"] = counter.most_common(1)[0][0] if counter else None
        stats.append(entry)
    return stats


def group_totals(headers, types, rows):
    """Sum a money-like numeric column by a low-cardinality text column."""
    group_col = None
    for col, kind in enumerate(types):
        if kind != "text":
            continue
        unique = {row[col] for row in rows if row[col] is not None}
        if 2 <= len(unique) <= 12 and "id" not in headers[col].lower():
            group_col = col
            break
    if group_col is None:
        return None

    numeric_cols = [col for col, kind in enumerate(types) if kind == "number"]
    if not numeric_cols:
        return None
    money_words = ("total", "amount", "revenue", "sales", "value", "price")
    value_col = numeric_cols[-1]
    for word in money_words:
        match = next(
            (c for c in numeric_cols if word in headers[c].lower()), None
        )
        if match is not None:
            value_col = match
            break

    totals = Counter()
    counts = Counter()
    for row in rows:
        label = row[group_col] if row[group_col] is not None else "(blank)"
        counts[label] += 1
        if isinstance(row[value_col], (int, float)):
            totals[label] += row[value_col]
    table = sorted(totals.items(), key=lambda item: item[1], reverse=True)
    return {
        "group_column": headers[group_col],
        "value_column": headers[value_col],
        "rows": [(label, counts[label], total) for label, total in table],
    }


# ---------------------------------------------------------------- workbook

TITLE_FONT = Font(name="Calibri", size=16, bold=True, color=GREEN)
HEADING_FONT = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
HEADING_FILL = PatternFill("solid", fgColor=GREEN)
LABEL_FONT = Font(name="Calibri", size=11, bold=True)
THIN_BORDER = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)


def style_header_row(sheet, row, columns):
    for col in range(1, columns + 1):
        cell = sheet.cell(row=row, column=col)
        cell.font = HEADING_FONT
        cell.fill = HEADING_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = THIN_BORDER


def set_widths(sheet, widths):
    for index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(index)].width = width


def write_summary(sheet, source_name, log, stats, groups):
    sheet.title = "Summary"
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "portrait"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    set_widths(sheet, [28, 18, 16, 16, 16, 16, 22])

    sheet["A1"] = "Data report"
    sheet["A1"].font = TITLE_FONT
    sheet["A2"] = f"Source file: {source_name}"
    sheet["A3"] = f"Generated: {date.today().isoformat()}"
    for cell in ("A2", "A3"):
        sheet[cell].font = Font(name="Calibri", size=11, color="595959")

    sheet["A5"] = "Cleaning log"
    sheet["A5"].font = Font(name="Calibri", size=13, bold=True, color=GREEN)
    log_lines = [
        ("Rows read", log["rows_in"]),
        ("Empty rows removed", log["empty_rows_removed"]),
        ("Duplicate rows removed", log["duplicate_rows_removed"]),
        ("Casing variants unified", log["case_variants_unified"]),
        ("Rows in clean data", log["rows_out"]),
        ("Missing cells left blank", log["missing_cells"]),
    ]
    row = 6
    for label, value in log_lines:
        sheet.cell(row=row, column=1, value=label).font = LABEL_FONT
        sheet.cell(row=row, column=2, value=value).alignment = Alignment(
            horizontal="right"
        )
        if row % 2 == 0:
            for col in (1, 2):
                sheet.cell(row=row, column=col).fill = PatternFill(
                    "solid", fgColor=GREY
                )
        row += 1

    row += 1
    sheet.cell(row=row, column=1, value="Column statistics").font = Font(
        name="Calibri", size=13, bold=True, color=GREEN
    )
    row += 1
    headings = ["Column", "Type", "Values", "Missing", "Sum / unique", "Average", "Min to max / most common"]
    for col, heading in enumerate(headings, start=1):
        sheet.cell(row=row, column=col, value=heading)
    style_header_row(sheet, row, len(headings))
    row += 1
    for entry in stats:
        sheet.cell(row=row, column=1, value=entry["column"]).font = LABEL_FONT
        sheet.cell(row=row, column=2, value=entry["type"])
        sheet.cell(row=row, column=3, value=entry["count"])
        sheet.cell(row=row, column=4, value=entry["missing"])
        if entry["type"] == "number" and "sum" not in entry:
            sheet.cell(row=row, column=5, value=entry["unique"])
            sheet.cell(row=row, column=7, value="ID column")
        elif entry["type"] == "number":
            sheet.cell(row=row, column=5, value=entry["sum"]).number_format = "#,##0.00"
            if entry["average"] is not None:
                avg = sheet.cell(row=row, column=6, value=round(entry["average"], 2))
                avg.number_format = "#,##0.00"
            sheet.cell(
                row=row, column=7, value=f"{entry['min']:,} to {entry['max']:,}"
            )
        elif entry["type"] == "date":
            sheet.cell(row=row, column=5, value=entry["unique"])
            sheet.cell(
                row=row,
                column=7,
                value=f"{entry['min'].isoformat()} to {entry['max'].isoformat()}",
            )
        else:
            sheet.cell(row=row, column=5, value=entry["unique"])
            sheet.cell(row=row, column=7, value=entry["top"])
        for col in range(1, 8):
            cell = sheet.cell(row=row, column=col)
            cell.border = THIN_BORDER
            if col > 1:
                cell.alignment = Alignment(horizontal="center")
        row += 1

    if groups:
        row += 1
        title = (
            f"{groups['value_column']} by {groups['group_column']}"
        )
        sheet.cell(row=row, column=1, value=title).font = Font(
            name="Calibri", size=13, bold=True, color=GREEN
        )
        row += 1
        for col, heading in enumerate(
            [groups["group_column"], "Rows", groups["value_column"]], start=1
        ):
            sheet.cell(row=row, column=col, value=heading)
        style_header_row(sheet, row, 3)
        first_data_row = row + 1
        row = first_data_row
        for label, count, total in groups["rows"]:
            sheet.cell(row=row, column=1, value=label).font = LABEL_FONT
            sheet.cell(row=row, column=2, value=count)
            total_cell = sheet.cell(row=row, column=3, value=total)
            total_cell.number_format = "#,##0.00"
            for col in range(1, 4):
                cell = sheet.cell(row=row, column=col)
                cell.border = THIN_BORDER
                if col > 1:
                    cell.alignment = Alignment(horizontal="right")
            row += 1
        sheet.cell(row=row, column=1, value="Total").font = LABEL_FONT
        grand = sheet.cell(
            row=row, column=3, value=sum(total for _, _, total in groups["rows"])
        )
        grand.number_format = "#,##0.00"
        grand.font = LABEL_FONT
        for col in range(1, 4):
            sheet.cell(row=row, column=col).fill = PatternFill(
                "solid", fgColor=LIGHT_GREEN
            )

        chart = BarChart()
        chart.type = "col"
        chart.title = title
        chart.y_axis.title = groups["value_column"]
        chart.x_axis.title = groups["group_column"]
        chart.legend = None
        chart.height = 7
        chart.width = 13
        data = Reference(
            sheet, min_col=3, min_row=first_data_row - 1, max_row=row - 1
        )
        categories = Reference(
            sheet, min_col=1, min_row=first_data_row, max_row=row - 1
        )
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(categories)
        chart.shape = 4
        sheet.add_chart(chart, f"E{first_data_row - 2}")

    sheet.print_title_rows = "1:1"


def write_clean_data(sheet, headers, types, rows):
    sheet.append(headers)
    for row in rows:
        sheet.append(row)

    table = Table(displayName="CleanData", ref=f"A1:{get_column_letter(len(headers))}{len(rows) + 1}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium9", showRowStripes=True
    )
    sheet.add_table(table)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = table.ref
    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = "landscape"
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.print_title_rows = "1:1"

    for col, kind in enumerate(types, start=1):
        longest = len(str(headers[col - 1]))
        for row in rows:
            value = row[col - 1]
            if value is not None:
                longest = max(longest, len(str(value)))
        sheet.column_dimensions[get_column_letter(col)].width = min(
            max(longest + 3, 12), 38
        )
        if kind == "date":
            fmt = "yyyy-mm-dd"
        elif kind == "number":
            has_decimals = any(
                isinstance(row[col - 1], float) and row[col - 1] % 1
                for row in rows
            )
            fmt = "#,##0.00" if has_decimals else "#,##0"
        else:
            continue
        for row_index in range(2, len(rows) + 2):
            cell = sheet.cell(row=row_index, column=col)
            if isinstance(cell.value, (int, float, date)):
                cell.number_format = fmt


def build_report(input_path, output_path, sheet=None):
    raw_rows = read_input(input_path, sheet)
    headers, types, rows, log = clean_rows(raw_rows)
    stats = column_stats(headers, types, rows)
    groups = group_totals(headers, types, rows)

    book = Workbook()
    write_summary(book.active, Path(input_path).name, log, stats, groups)
    write_clean_data(book.create_sheet("Clean Data"), headers, types, rows)
    book.save(output_path)
    return log, stats, groups


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Clean a CSV or Excel file and build a formatted Excel report."
    )
    parser.add_argument("input", help="input .csv or .xlsx file")
    parser.add_argument(
        "-o", "--output", help="output .xlsx file (default: <input>-report.xlsx)"
    )
    parser.add_argument("--sheet", help="sheet name to read from an Excel input")
    args = parser.parse_args(argv)

    input_path = Path(args.input)
    if not input_path.exists():
        parser.error(f"file not found: {input_path}")
    output_path = Path(args.output) if args.output else input_path.with_name(
        f"{input_path.stem}-report.xlsx"
    )

    try:
        log, _stats, _groups = build_report(input_path, output_path, args.sheet)
    except (ValueError, KeyError) as error:
        print(f"Error: {error}", file=sys.stderr)
        return 1

    print(f"Read {log['rows_in']} rows from {input_path.name}")
    print(f"Removed {log['empty_rows_removed']} empty rows")
    print(f"Removed {log['duplicate_rows_removed']} duplicate rows")
    print(f"Unified {log['case_variants_unified']} casing variants")
    print(f"Clean data: {log['rows_out']} rows, {log['missing_cells']} missing cells")
    print(f"Report saved to {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
