import argparse
import csv
import gzip
import os
from typing import List

import xlsxwriter


CSV_COLS = [
    "date",
    "date_added",
    "user",
    "phone",
    "account",
    "amount",
    "balance_available",
    "balance",
    "direction",
    "type",
    "comment",
    "creator",
    "payment_status",
    "consider_in_balance",
    "trip_id",
    "id",
]


def normalize_header(header: List[str]) -> List[str]:
    # In our exported CSV the first field could start with UTF-8 BOM marker.
    if header and header[0].startswith("\ufeff"):
        header[0] = header[0].lstrip("\ufeff")
    return header


def convert_month(input_csv_gz: str, output_xlsx: str, sheet_max_rows: int = 1048576) -> None:
    os.makedirs(os.path.dirname(output_xlsx) or ".", exist_ok=True)

    workbook = xlsxwriter.Workbook(
        output_xlsx,
        {
            "constant_memory": True,
            # Keep numbers as strings; taxiCRM values often include leading zeros / localization.
            "strings_to_urls": False,
        },
    )

    def new_sheet(sheet_no: int, header: List[str]):
        ws = workbook.add_worksheet(f"tx_{sheet_no}")
        header_fmt = workbook.add_format({"bold": True})
        for c, h in enumerate(header):
            ws.write(0, c, h, header_fmt)
        return ws

    with gzip.open(input_csv_gz, "rt", encoding="utf-8", newline="") as f:
        reader = csv.reader(f, delimiter=";", quotechar='"')
        header = next(reader)
        header = normalize_header(header)

        sheet_no = 1
        ws = new_sheet(sheet_no, header)
        row_in_sheet = 0  # data rows only (header is row 0)

        for row in reader:
            if row_in_sheet >= sheet_max_rows:
                sheet_no += 1
                ws = new_sheet(sheet_no, header)
                row_in_sheet = 0

            out_row = row_in_sheet + 1  # +1 for header row
            for col, val in enumerate(row):
                ws.write(out_row, col, val)
            row_in_sheet += 1

    workbook.close()


def main() -> None:
    ap = argparse.ArgumentParser(description="Convert taxiCRM transactions CSV.GZ to XLSX (Excel).")
    ap.add_argument(
        "--in",
        dest="input_path",
        required=True,
        help="Path to transactions_YYYY-MM.csv.gz",
    )
    ap.add_argument(
        "--out",
        dest="output_path",
        required=True,
        help="Path to output transactions_YYYY-MM.xlsx",
    )
    ap.add_argument(
        "--sheet-max-rows",
        dest="sheet_max_rows",
        type=int,
        default=1048576,
        help="Excel limit per sheet (default: 1048576).",
    )
    args = ap.parse_args()

    convert_month(args.input_path, args.output_path, sheet_max_rows=args.sheet_max_rows)
    print("OK", args.output_path)


if __name__ == "__main__":
    main()

