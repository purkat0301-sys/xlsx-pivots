# How xlsx-pivots was checked

The example workbooks are built by `scripts/make_examples.py` from a small zip/XML writer in `tests/xlsx_builder.py`. They are not files saved by Excel.

- `examples/clean.xlsx` has no pivot table part. CI requires a report of zero pivot tables.
- `examples/pivots.xlsx` has one pivot, `SalesPivot` on `Summary`, location `E1:G8`, cache source `Orders!A1:B20`, and a data field `Sum of Amount`. The unit tests require those values, and CI diffs the full output.
- Encrypted packages are refused.

This is a structural read of the OOXML pivot table and pivot cache definition parts. It does not extract cache records.
