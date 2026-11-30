> **Need to see which pivot tables a workbook still holds, and which range they still read, before you move a source sheet? Start here.**
> xlsx-pivots lists every pivot table in an `.xlsx`: the sheet it sits on, its name, its location, the worksheet source of its cache, and the data fields. It does not change the file and does not extract the cache to CSV.

<div align="center">

# xlsx-pivots

**Which pivot tables are in this workbook, and where do they get their rows?**

[![CI](https://github.com/purkat0301-sys/xlsx-pivots/actions/workflows/ci.yml/badge.svg)](https://github.com/purkat0301-sys/xlsx-pivots/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-3776AB.svg)](pyproject.toml)
[![Dependencies: 0](https://img.shields.io/badge/dependencies-0-brightgreen.svg)](pyproject.toml)

<img src="docs/pivots.svg" alt="xlsx-pivots listing a SalesPivot table, its location and its worksheet source" width="900">

<sub>Real output on the made-up workbook in <a href="examples">examples/</a>. Made with <a href="https://github.com/purkat0301-sys/readme-shots">readme-shots</a>.</sub>

</div>

---

## Why

A pivot can still point at `Orders!A1:B20` after that sheet was renamed, or sit on a summary sheet nobody thought to mention. xlsx-pivots prints the inventory so you can see the links before you restructure the file.

## Quick start

```bash
pip install git+https://github.com/purkat0301-sys/xlsx-pivots

xlsx-pivots workbook.xlsx
xlsx-pivots workbook.xlsx --format json
```

Exit 0 after a successful read. This is an inventory, not a pass/fail lint, and not a cache dump. Exit 2 if the file cannot be read.

## What it reports

Each line is `sheet`, `name`, `location`, the cache source (a `Sheet!A1:D20` range when the cache is a worksheet source), and the data field names.

## Use it in CI

```yaml
- run: pip install git+https://github.com/purkat0301-sys/xlsx-pivots
- run: xlsx-pivots templates/*.xlsx
```

## Limitations

- Reads `.xlsx` / `.xlsm`. Not `.xls`, `.xlsb` or `.ods`. Encrypted files are refused.
- External, consolidation and scenario cache sources are labelled by type; their connection strings are not expanded in 0.1.0.
- Cache records are not extracted. A GitHub project that dumps a pivot cache to CSV is a different job.
- Slicers and timeline parts are not listed in 0.1.0.
- Tested on made-up workbooks, not on a live shared-drive corpus.

## Compared with other options

Spreadsheet libraries can expose pivot tables as part of a general API. A GitHub search on 2026-12-01 found a cache-to-CSV extractor, not a dedicated inventory CLI. Related: [xlsx-tables](https://github.com/purkat0301-sys/xlsx-tables), [xlsx-lists](https://github.com/purkat0301-sys/xlsx-lists), [xlsx-links](https://github.com/purkat0301-sys/xlsx-links).

## Develop

```bash
python -m pip install -r requirements-dev.txt -e .
python -m pytest
```

Dependencies are pinned in `requirements-dev.txt`, and the workflow actions are pinned to commit SHAs. Plan: [ROADMAP.md](ROADMAP.md). Changes: [CHANGELOG.md](CHANGELOG.md). How it was checked: [docs/EVAL.md](docs/EVAL.md).

## License

MIT, see [LICENSE](LICENSE).
