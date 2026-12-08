"""Inspect a UTF-8 CSV and optionally export its fields as literal Excel text."""
import argparse
import csv
import os
from pathlib import Path
import re
import sys
from tempfile import TemporaryDirectory

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell

# XML 1.0 forbids these code points even in otherwise valid UTF-8 input.
INVALID_XML_TEXT = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff]")


def risk(value):
    token = value.strip()
    if re.fullmatch(r"[+-]?0[0-9]+", token):
        return "leading zero"
    if re.fullmatch(r"[+-]?[0-9]{16,}", token):
        return "long integer"
    if re.fullmatch(r"[0-9]{1,2}/[0-9]{1,2}/[0-9]{2,4}", token):
        return "date-like text"
    if token.startswith("="):
        return "formula-like text"
    return None


def run(source, delimiter, destination):
    count = 0
    with TemporaryDirectory(dir=destination.parent if destination else None) as tmp:
        book = Workbook(write_only=True) if destination else None
        sheet = book.create_sheet("CSV") if book else None
        try:
            with source.open(encoding="utf-8-sig", newline="") as stream:
                for row, fields in enumerate(csv.reader(stream, delimiter=delimiter, strict=True), 1):
                    cells = []
                    if book and (row > 1048576 or len(fields) > 16384):
                        raise ValueError("input exceeds Excel worksheet dimensions")
                    for column, value in enumerate(fields, 1):
                        reason = risk(value)
                        if reason:
                            count += 1
                            print(f"row {row}, column {column}: {reason}")
                        if book:
                            if len(value.encode("utf-16-le")) // 2 > 32767 or INVALID_XML_TEXT.search(value):
                                raise ValueError(f"cell at row {row}, column {column} cannot be stored losslessly")
                            cell = WriteOnlyCell(sheet, value=value)
                            cell.data_type = "s"
                            cells.append(cell)
                    if book:
                        sheet.append(cells)
            if book:
                staged = Path(tmp) / "result.xlsx"
                book.save(staged)
                os.link(staged, destination)
        finally:
            if book:
                if not sheet.closed:
                    sheet.close()
                book.close()
    print(f"{count} flagged field(s)")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("csv", type=Path)
    parser.add_argument("--xlsx", type=Path, help="create a new workbook with every field stored as text")
    parser.add_argument("--delimiter", default=",", choices=[",", ";", "|", "tab"])
    args = parser.parse_args()
    try:
        run(args.csv, "\t" if args.delimiter == "tab" else args.delimiter, args.xlsx)
    except (ValueError, OSError, csv.Error) as exc:
        parser.exit(1, f"cellcheck: {exc}\n")


if __name__ == "__main__":
    main()
