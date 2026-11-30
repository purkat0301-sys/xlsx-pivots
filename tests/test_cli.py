import json
from pathlib import Path
from xlsx_pivots.cli import main

EX = Path(__file__).resolve().parents[1] / "examples"


def test_clean():
    assert main([str(EX / "clean.xlsx")]) == 0


def test_pivots(capsys):
    assert main([str(EX / "pivots.xlsx"), "--format", "json"]) == 0
    data = json.loads(capsys.readouterr().out)
    assert data["pivots"] == 1
    assert data["findings"][0]["source"] == "Orders!A1:B20"


def test_missing():
    assert main(["/no/file.xlsx"]) == 2
