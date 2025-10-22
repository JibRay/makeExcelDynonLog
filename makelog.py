#!/usr/bin/env python3
# Use this script to convert output CSV formatted files from Dynon Skyview
# to an Excel spreadsheet file. The local directory must contain a 'columns'
# file that contains a list of the columns to select for the output file.
# Each line in the 'columns' file contains the name of a column followed
# by an optional format specifier (see Excel documentation for formats).
#
# Example:
#  GPS Date & Time
#  Latitude (deg), 0.000000
#
import csv
import sys
from datetime import datetime
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font

def c_to_f(value):
    try:
        return int(float(value) * 9 / 5 + 32)
    except:
        print('conversion C to F failed, input value:', value)
        return value # If conversion fails just return the original content.

# The columns file contains a line for each output column. Each line contains the
# heading title text followed by an optional format spec. Return value is a tuple
# containing the titles array and formats dictionary.
def read_columns_file(path="columns"):
    titles = []
    formats = {}
    try:
        with open(path, 'r', encoding='utf-8') as f:
            for line in f:
                if line.strip():
                    parts = [part.strip() for part in line.strip().split(',', 1)]
                    column = parts[0]
                    titles.append(column)
                    if len(parts) == 2:
                        formats[column] = parts[1]
        return titles, formats
    except FileNotFoundError:
        print(f"Error: Column list file '{path}' not found.")
        sys.exit(1)

def convert_value(value, title, fmt):
    # Convert string value to int, float, or datetime based on format.
    if not value:
        return None

    value = value.strip()

    # Remove leading '+' for numeric fields
    if value.startswith('+'):
        value = value[1:]

    # If value is a temperature in C convert it to F.
    if 'deg F' in title:
        value = c_to_f(value)

    try:
        if fmt: # Format is optional, may be blank.
            fmt_lower = fmt.lower()
            # Handle date/time fields
            if any(token in fmt_lower for token in ["y", "m", "d", "h", "s"]):
                return datetime.strptime(value, "%Y-%m-%d %H:%M:%S")  # adjust as needed
            if '%' in fmt_lower:
                return float(value) / 100.0
            if '.' in fmt:
                return float(value)
            return int(value)
        else:
            # Auto-detect if no format given
            if value.isdigit():
                return int(value)
            return float(value) if '.' in value else value
    except Exception:
        return value  # fallback to original string if conversion fails

def main():
    if len(sys.argv) < 3:
        print("Usage: python3 makelog.py <input.csv> <output.xlsx>")
        sys.exit(1)

    csv_file = sys.argv[1]
    xlsx_file = sys.argv[2]
    selected_columns, column_formats = read_columns_file()
    column_widths = {col: len(col) for col in selected_columns}  # start with header length

    try:
        with open(csv_file, mode='r', newline='', encoding='utf-8') as f:
            reader = csv.DictReader(f)
            for i, _ in enumerate(reader.fieldnames):
                reader.fieldnames[i] = reader.fieldnames[i].replace('deg C', 'deg F')

            missing = [col for col in selected_columns if col not in reader.fieldnames]
            if missing:
                print(f"Error: Columns not found in CSV: {', '.join(missing)}")
                sys.exit(1)

            wb = Workbook()
            ws = wb.active
            ws.title = "Filtered Data"

            # Write header row
            bold_font = Font(bold=True)
            ws.append(selected_columns)
            for col_idx, col_name in enumerate(selected_columns, start=1):
                cell = ws.cell(row=1, column=col_idx)
                cell.font = bold_font

            ws.freeze_panes = "A2"

            # Process rows
            for row in reader:
                output_row = []
                for col in selected_columns:
                    raw = row[col]
                    fmt = column_formats.get(col)
                    value = convert_value(raw, col, fmt)
                    output_row.append(value)
                ws.append(output_row)

                # Update max width for column sizing
                for i, val in enumerate(output_row):
                    val_str = str(val) if val is not None else ''
                    col_name = selected_columns[i]
                    column_widths[col_name] = max(column_widths[col_name], len(val_str))

            # Apply formatting and width
            for col_idx, col_name in enumerate(selected_columns, start=1):
                col_letter = get_column_letter(col_idx)
                ws.column_dimensions[col_letter].width = column_widths[col_name] + 1

                fmt = column_formats.get(col_name)
                if fmt:
                    for row in ws.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
                        for cell in row:
                            cell.number_format = fmt

            wb.save(xlsx_file)
            print(f"\n✅ Output written to {xlsx_file}")

    except FileNotFoundError:
        print(f"Error: File '{csv_file}' not found.")
    except Exception as e:
        print(f"An error occurred: {e}")

if __name__ == "__main__":
    main()
