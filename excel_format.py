"""Format numeric columns of an Excel workbook in place.

Integer-like columns (integer dtype, or floats where every value mod 1 == 0)
get the format ``#,##0``. Float-like columns (at least one value with a
non-zero decimal part) get ``#,##0.0...`` with a configurable number of
decimals. Every column is widened to fit its contents, with a floor of
65 Excel pixels.
"""

import argparse
import json

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

# Excel pixel <-> character-width conversion for the default Calibri 11 font:
# pixels = round(width_chars * 7) + 5, so 65 px is a floor of (65 - 5) / 7 chars.
MIN_WIDTH_CHARS = (65 - 5) / 7
CHAR_PADDING = 1.5  # breathing room so autofit text isn't flush with the border
FILTER_ICON_CHARS = 32 / 7  # the filter dropdown icon is ~16 px wide


def _column_values(sheet, col_idx):
    """Yield non-empty data cell values (rows below the header) for a column."""
    for row in sheet.iter_rows(min_row=2, min_col=col_idx, max_col=col_idx):
        value = row[0].value
        if value is not None:
            yield value


def _is_numeric(value):
    return isinstance(value, (int, float)) and not isinstance(value, bool)


def format_excel(path, decimals=1, add_filter=True):
    """Format numeric columns of the workbook at ``path`` and save in place.

    decimals: either an int applied to every float column, or a dict mapping
    column header names to decimal counts (unlisted float columns get 1).
    add_filter: when True, add an AutoFilter to the header row of each sheet
    and widen columns to make room for the filter dropdown icon.
    """
    if isinstance(decimals, dict):
        per_column = decimals
        default_decimals = 1
    else:
        per_column = {}
        default_decimals = int(decimals)

    workbook = load_workbook(path)

    for sheet in workbook.worksheets:
        for col_idx in range(1, sheet.max_column + 1):
            letter = get_column_letter(col_idx)
            header = sheet.cell(row=1, column=col_idx).value
            values = list(_column_values(sheet, col_idx))

            numeric = bool(values) and all(_is_numeric(v) for v in values)

            if numeric:
                if all(v % 1 == 0 for v in values):
                    number_format = "#,##0"
                    rendered = [f"{int(v):,}" for v in values]
                else:
                    n = per_column.get(header, default_decimals)
                    number_format = "#,##0." + "0" * n
                    rendered = [f"{v:,.{n}f}" for v in values]

                for row in sheet.iter_rows(min_row=2, min_col=col_idx,
                                           max_col=col_idx):
                    if row[0].value is not None:
                        row[0].number_format = number_format
            else:
                rendered = [str(v) for v in values]

            content_width = max((len(text) for text in rendered), default=0)
            if header is not None:
                header_width = len(str(header))
                if add_filter:
                    header_width += FILTER_ICON_CHARS
                content_width = max(content_width, header_width)

            sheet.column_dimensions[letter].width = max(
                MIN_WIDTH_CHARS, content_width + CHAR_PADDING
            )

        if add_filter and sheet.max_row >= 1 and sheet.max_column >= 1:
            sheet.auto_filter.ref = sheet.dimensions

    workbook.save(path)
    workbook.close()


def main():
    parser = argparse.ArgumentParser(
        description="Format numeric columns of an Excel file in place."
    )
    parser.add_argument("path", help="Path to the .xlsx file")
    parser.add_argument(
        "--decimals",
        default="1",
        help="Decimals for float columns: an int for all columns, or a JSON "
             'dict of per-column overrides, e.g. \'{"column1": 2, "column2": 3}\'',
    )
    parser.add_argument(
        "--no-filter",
        action="store_true",
        help="Don't add an AutoFilter to the header row",
    )
    args = parser.parse_args()

    raw = args.decimals.strip()
    decimals = json.loads(raw) if raw.startswith("{") else int(raw)
    format_excel(args.path, decimals=decimals, add_filter=not args.no_filter)


if __name__ == "__main__":
    main()