"""Command line for xlsx-pivots."""
from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from . import __version__
from .scan import scan


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(
        prog="xlsx-pivots",
        description="List pivot tables in an .xlsx, with name, location and source range.",
    )
    p.add_argument("--version", action="version", version=f"xlsx-pivots {__version__}")
    p.add_argument("file")
    p.add_argument("--format", choices=("text", "json"), default="text")
    a = p.parse_args(argv)
    try:
        findings = scan(Path(a.file))
    except (OSError, ValueError) as e:
        print(f"error: {e}", file=sys.stderr)
        return 2
    if a.format == "json":
        payload = []
        for f in findings:
            row = dict(f.__dict__)
            row["data_fields"] = list(f.data_fields)
            payload.append(row)
        json.dump({"pivots": len(findings), "findings": payload}, sys.stdout, indent=2)
        sys.stdout.write("\n")
    else:
        print(f"{len(findings)} pivot table(s)")
        for f in findings:
            print(f"  {f.line()}")
    return 0
