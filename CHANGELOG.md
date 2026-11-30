# Changelog

## 0.1.0 - 2026-12-01

- List pivot tables in an `.xlsx` / `.xlsm`, with name, location, worksheet cache source and data field names.
- `--format json`. Exit 0 after a successful read (this is an inventory, not a cache dump). Encrypted workbooks are refused.
- Zero runtime dependencies. Tests and example outputs are checked on Python 3.10-3.13.
