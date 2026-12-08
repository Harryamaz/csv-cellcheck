# CSV Cellcheck

Inspect a UTF-8 delimited file before opening it in Excel. Cellcheck reports the row and column of digit strings with leading zeros, integers with 16 or more digits, slash-form dates and expressions beginning with an equals sign. The optional workbook stores every field as literal text, including headers and formulas. Original CSV files are read only.

## Quick start

Use Python 3.10 or later in a virtual environment.

    python -m pip install -r requirements.txt
    python cellcheck.py sample.csv
    python cellcheck.py sample.csv --xlsx preserved.xlsx
    python -m unittest discover -s tests -v

The sample yields three flagged fields in row 2. For semicolon-separated input add `--delimiter ';'`. Tab and pipe delimiters are supported. Input is processed locally. The report identifies field positions without printing their contents.

## Limits

The scan uses pattern matching and cannot predict every conversion across spreadsheet applications or locales. Text export also stores ordinary numbers as text, so convert selected columns before doing arithmetic. Excel treats empty fields as blank cells. Export rejects oversized cells and worksheets and refuses to overwrite existing files. The output directory must support hard links.

## Contributing

To report an unexpected conversion, include a small synthetic CSV, the spreadsheet application and locale, and the expected result. Run the tests before submitting a change.

Initial implementation and tests prepared with OpenAI Codex. Licensed under Apache 2.0.
