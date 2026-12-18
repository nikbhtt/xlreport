"""Load CSV files into an in-memory SQLite database with inferred column types."""
from __future__ import annotations

import csv
import re
import sqlite3
from dataclasses import dataclass, field
from pathlib import Path

INT = re.compile(r"^[+-]?\d+$")
FLOAT = re.compile(r"^[+-]?(\d+\.\d*|\.\d+|\d+)([eE][+-]?\d+)?$")
GROUPED = re.compile(r"^[+-]?\d{1,3}(,\d{2,3})+(\.\d+)?$")  # 1,234.50 and Indian 1,23,456.00
CURRENCY = re.compile(r"^[₹$€£]\s?")
NULLS = {"", "na", "n/a", "null", "none", "-"}


@dataclass
class TableInfo:
    name: str
    source: str
    rows: int
    columns: dict[str, str]
    notes: list[str] = field(default_factory=list)
    renamed: dict[str, str] = field(default_factory=dict)
    cleaned: int = 0


def _clean_number(raw: str) -> str:
    s = CURRENCY.sub("", raw.strip())
    if s.endswith("%"):
        s = s[:-1]
    if s.startswith("(") and s.endswith(")"):  # accounting negative
        s = "-" + s[1:-1]
    if GROUPED.match(s):
        s = s.replace(",", "")
    return s


def infer_type(values: list[str]) -> str:
    seen = [v for v in values if v.strip().lower() not in NULLS]
    if not seen:
        return "TEXT"
    cleaned = [_clean_number(v) for v in seen]
    if all(INT.match(c) for c in cleaned):
        return "INTEGER"
    if all(FLOAT.match(c) for c in cleaned):
        return "REAL"
    return "TEXT"


def convert(raw: str, kind: str):
    if raw is None or raw.strip().lower() in NULLS:
        return None
    if kind == "INTEGER":
        return int(_clean_number(raw))
    if kind == "REAL":
        return float(_clean_number(raw))
    return raw.strip()


def safe_name(name: str) -> str:
    s = re.sub(r"\W+", "_", name.strip()).strip("_").lower()
    if not s:
        raise ValueError(f"cannot make a column or table name from {name!r}")
    return "_" + s if s[0].isdigit() else s


def load_csv(conn: sqlite3.Connection, table: str, path: Path, delimiter: str = ",",
             encoding: str = "utf-8-sig") -> TableInfo:
    with path.open(newline="", encoding=encoding) as fh:
        reader = csv.reader(fh, delimiter=delimiter)
        try:
            header = next(reader)
        except StopIteration:
            raise ValueError(f"{path.name}: file is empty") from None
        rows = [r for r in reader if any(c.strip() for c in r)]
    names, notes = [], []
    for h in header:
        n = safe_name(h)
        while n in names:
            n += "_2"
        names.append(n)
    width = len(names)
    short = sum(1 for r in rows if len(r) != width)
    if short:
        notes.append(f"{short} row(s) had a different number of fields than the header and were padded or cut")
    rows = [(r + [""] * width)[:width] for r in rows]
    types = {n: infer_type([r[i] for r in rows]) for i, n in enumerate(names)}
    cols = ", ".join(f'"{n}" {t}' for n, t in types.items())
    conn.execute(f'DROP TABLE IF EXISTS "{table}"')
    conn.execute(f'CREATE TABLE "{table}" ({cols})')
    marks = ", ".join("?" * width)
    conn.executemany(f'INSERT INTO "{table}" VALUES ({marks})',
                     [[convert(v, types[n]) for v, n in zip(r, names)] for r in rows])
    renamed = {h: n for h, n in zip(header, names) if h != n}
    cleaned = sum(1 for r in rows for v, n in zip(r, names)
                  if types[n] != "TEXT" and v.strip().lower() not in NULLS and _clean_number(v) != v.strip())
    return TableInfo(name=table, source=str(path), rows=len(rows), columns=types, notes=notes,
                     renamed=renamed, cleaned=cleaned)


def attach_sqlite(conn: sqlite3.Connection, alias: str, path: Path) -> TableInfo:
    if not path.exists():
        raise ValueError(f"database not found: {path}")
    uri = f"file:{path.resolve().as_posix()}?mode=ro"
    conn.execute(f"ATTACH DATABASE ? AS {safe_name(alias)}", (uri,))
    tables = [r[0] for r in conn.execute(f"SELECT name FROM {safe_name(alias)}.sqlite_master WHERE type='table'")]
    return TableInfo(name=safe_name(alias), source=str(path), rows=len(tables),
                     columns={t: "TABLE" for t in tables})
