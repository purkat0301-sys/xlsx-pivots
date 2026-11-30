from pathlib import Path
from xlsx_pivots.scan import scan

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert scan(EX / "clean.xlsx") == []


def test_pivots():
    findings = scan(EX / "pivots.xlsx")
    assert len(findings) == 1
    p = findings[0]
    assert p.sheet == "Summary"
    assert p.name == "SalesPivot"
    assert p.location == "E1:G8"
    assert p.source == "Orders!A1:B20"
    assert p.cache_id == "1"
    assert p.data_fields == ("Sum of Amount",)
