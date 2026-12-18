"""xlreport command line."""
from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path

from .build import build
from .spec import SpecError, load_spec


def _params(items: list[str]) -> dict[str, str]:
    out = {}
    for item in items:
        if "=" not in item:
            raise SpecError(f"--param needs name=value, got {item!r}")
        k, v = item.split("=", 1)
        out[k.strip()] = v.strip()
    return out


def main(argv: list[str] | None = None) -> int:
    p = argparse.ArgumentParser(prog="xlreport", description="Build formatted Excel reports from CSV/SQLite with a YAML spec.")
    sub = p.add_subparsers(dest="cmd", required=True)
    for name, help_ in (("build", "build the workbook"), ("check", "validate the spec and run every query without writing")):
        s = sub.add_parser(name, help=help_)
        s.add_argument("spec", type=Path)
        s.add_argument("--param", action="append", default=[], metavar="NAME=VALUE",
                       help="value for a :name placeholder in the queries (repeatable)")
        if name == "build":
            s.add_argument("--out", type=Path, required=True)
            s.add_argument("--as-of", help="timestamp shown on the Summary sheet (YYYY-MM-DD or ISO); default now")
    args = p.parse_args(argv)
    try:
        spec = load_spec(args.spec)
        params = _params(args.param)
        if args.cmd == "check":
            r = build(spec, None, params)
            for name, n in r.sheet_rows.items():
                print(f"ok  {name}: {n} rows")
            for label, v in r.kpis.items():
                print(f"ok  KPI {label}: {v}")
        else:
            as_of = datetime.fromisoformat(args.as_of) if args.as_of else None
            r = build(spec, args.out, params, as_of)
            print(f"wrote {args.out} ({len(r.sheet_rows)} sheets, {sum(r.sheet_rows.values())} rows)")
        for w in r.warnings:
            print(f"warning: {w}", file=sys.stderr)
        return 0
    except (SpecError, ValueError, OSError) as exc:
        print(f"xlreport: {exc}", file=sys.stderr)
        return 2
