"""Run the spec's queries and write the workbook."""
from __future__ import annotations

import re
import sqlite3
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from . import __version__
from .load import TableInfo, attach_sqlite, load_csv, safe_name
from .spec import COLORS, FORMATS, OPS, Spec, SpecError

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
TOTAL_FONT = Font(bold=True)
ISO_DATE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
WRITE_ACTIONS = {sqlite3.SQLITE_INSERT, sqlite3.SQLITE_UPDATE, sqlite3.SQLITE_DELETE,
                 sqlite3.SQLITE_DROP_TABLE, sqlite3.SQLITE_CREATE_TABLE, sqlite3.SQLITE_ATTACH,
                 sqlite3.SQLITE_DETACH, sqlite3.SQLITE_ALTER_TABLE, sqlite3.SQLITE_PRAGMA}


@dataclass
class Result:
    columns: list[str]
    rows: list[tuple]


@dataclass
class BuildReport:
    path: Path | None
    tables: list[TableInfo]
    sheet_rows: dict[str, int]
    kpis: dict[str, object]
    warnings: list[str]


def _read_only(action, *_):
    return sqlite3.SQLITE_DENY if action in WRITE_ACTIONS else sqlite3.SQLITE_OK


def open_sources(spec: Spec) -> tuple[sqlite3.Connection, list[TableInfo]]:
    conn = sqlite3.connect("file::memory:", uri=True)
    tables = []
    for name, src in spec.sources.items():
        path = (spec.base_dir / (src.get("csv") or src["sqlite"])).resolve()
        if "csv" in src:
            if not path.exists():
                raise SpecError(f"source {name}: file not found: {path}")
            tables.append(load_csv(conn, safe_name(name), path, src.get("delimiter", ","),
                                   src.get("encoding", "utf-8-sig")))
        else:
            tables.append(attach_sqlite(conn, name, path))
    conn.set_authorizer(_read_only)  # report queries can read, never change data
    return conn, tables


def run_query(conn: sqlite3.Connection, sql: str, params: dict[str, str], where: str) -> Result:
    body = sql.strip().rstrip(";")
    if ";" in body:
        raise SpecError(f"{where}: one SQL statement per query")
    if not re.match(r"(?is)^\s*(select|with)\b", body):
        raise SpecError(f"{where}: queries must start with SELECT or WITH")
    try:
        cur = conn.execute(body, params)
    except sqlite3.Error as exc:
        raise SpecError(f"{where}: SQL error: {exc}") from None
    return Result([d[0] for d in cur.description], cur.fetchall())


def _check_columns(sheet, cols: list[str]) -> None:
    wanted = set(sheet.formats) | set(sheet.totals) | {h.column for h in sheet.highlight}
    if sheet.chart:
        wanted |= {sheet.chart.x, *sheet.chart.y}
    missing = sorted(wanted - set(cols))
    if missing:
        raise SpecError(f"sheet {sheet.name!r}: column(s) {', '.join(missing)} not in query result; "
                        f"available: {', '.join(cols)}")


def _cell_value(v, fmt: str | None):
    if fmt == "date" and isinstance(v, str) and ISO_DATE.match(v):
        return date.fromisoformat(v)
    return v


def _shown_len(v, fmt: str | None) -> int:
    """Approximate width of the value as Excel will display it, so numbers never show as ###."""
    if v is None:
        return 0
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        if fmt == "percent":
            return len(f"{v * 100:.1f}%")
        if fmt in ("inr", "usd", "number"):
            return len(f"{v:,.2f}") + (3 if fmt != "number" else 0)
        if fmt == "int":
            return len(f"{v:,.0f}")
    return len(str(v))


def _write_table(ws, res: Result, sheet) -> tuple[int, int]:
    ws.append(res.columns)
    for c in ws[1]:
        c.fill, c.font = HEADER_FILL, HEADER_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
    for row in res.rows:
        ws.append([_cell_value(v, sheet.formats.get(col)) for v, col in zip(row, res.columns)])
    last = len(res.rows) + 1
    ncols = len(res.columns)
    for idx, col in enumerate(res.columns, 1):
        fmt = sheet.formats.get(col)
        letter = get_column_letter(idx)
        if fmt:
            for r in range(2, last + 1):
                ws[f"{letter}{r}"].number_format = FORMATS[fmt]
        width = max([len(str(col))] + [_shown_len(r[idx - 1], fmt) for r in res.rows])
        if col in sheet.totals:  # the total is the widest number in the column
            width = max(width, _shown_len(sum(r[idx - 1] or 0 for r in res.rows), fmt))
        ws.column_dimensions[letter].width = min(max(width + 2, 10), 60)
    ws.freeze_panes = "A2"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if res.rows:
        ws.auto_filter.ref = f"A1:{get_column_letter(ncols)}{last}"
    return last, ncols


def _totals(ws, res: Result, sheet, last: int) -> None:
    if not sheet.totals:
        return
    row = last + 1
    ws.cell(row=row, column=1, value="Total").font = TOTAL_FONT
    for col in sheet.totals:
        idx = res.columns.index(col) + 1
        letter = get_column_letter(idx)
        cell = ws.cell(row=row, column=idx, value=f"=SUM({letter}2:{letter}{last})")
        cell.font = TOTAL_FONT
        if col in sheet.formats:
            cell.number_format = FORMATS[sheet.formats[col]]


def _highlights(ws, res: Result, sheet, last: int) -> None:
    if not res.rows:
        return
    for h in sheet.highlight:
        letter = get_column_letter(res.columns.index(h.column) + 1)
        ws.conditional_formatting.add(
            f"{letter}2:{letter}{last}",
            CellIsRule(operator=OPS[h.op], formula=[repr(h.value)],
                       fill=PatternFill("solid", fgColor=COLORS[h.color], bgColor=COLORS[h.color])))


def _chart(ws, res: Result, sheet, last: int, ncols: int) -> None:
    c = sheet.chart
    if not c or not res.rows:
        return
    chart = {"bar": BarChart, "column": BarChart, "line": LineChart, "pie": PieChart}[c.type]()
    if c.type == "bar":
        chart.type = "bar"
    elif c.type == "column":
        chart.type = "col"
    chart.title = c.title or sheet.name
    xi = res.columns.index(c.x) + 1
    for y in c.y:
        yi = res.columns.index(y) + 1
        chart.add_data(Reference(ws, min_col=yi, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(ws, min_col=xi, min_row=2, max_row=last))
    chart.height, chart.width = 8, 16
    ws.add_chart(chart, f"{get_column_letter(ncols + 2)}2")


def build(spec: Spec, out: Path | None, params: dict[str, str] | None = None,
          as_of: datetime | None = None) -> BuildReport:
    values = {**spec.params, **(params or {})}
    as_of = as_of or datetime.now().replace(microsecond=0)
    conn, tables = open_sources(spec)
    warnings = [f"{t.name}: {n}" for t in tables for n in t.notes]
    try:
        results = {}
        for sheet in spec.sheets:
            res = run_query(conn, sheet.query, values, f"sheet {sheet.name!r}")
            _check_columns(sheet, res.columns)
            if not res.rows:
                warnings.append(f"sheet {sheet.name!r}: query returned no rows")
            results[sheet.name] = res
        kpis = {}
        for k in spec.kpis:
            res = run_query(conn, k.query, values, f"kpi {k.label!r}")
            if len(res.columns) != 1 or len(res.rows) != 1:
                raise SpecError(f"kpi {k.label!r}: query must return exactly one value")
            kpis[k.label] = res.rows[0][0]
    finally:
        conn.close()

    report = BuildReport(path=out, tables=tables, sheet_rows={n: len(r.rows) for n, r in results.items()},
                         kpis=kpis, warnings=warnings)
    if out is None:
        return report

    wb = Workbook()
    summary = wb.active
    summary.title = "Summary"
    summary["A1"] = spec.title
    summary["A1"].font = Font(bold=True, size=16)
    summary["A2"] = f"As of {as_of.isoformat(sep=' ')}"
    row = 3
    for k, v in sorted(values.items()):
        summary.cell(row=row, column=1, value=k)
        summary.cell(row=row, column=2, value=v)
        row += 1
    row += 1
    for k in spec.kpis:
        summary.cell(row=row, column=1, value=k.label).font = Font(bold=True)
        cell = summary.cell(row=row, column=2, value=kpis[k.label])
        cell.number_format = FORMATS[k.format]
        row += 1
    row += 1
    summary.cell(row=row, column=1, value="Sheets").font = Font(bold=True)
    for sheet in spec.sheets:
        row += 1
        link = summary.cell(row=row, column=1, value=sheet.name)
        link.hyperlink = f"#'{sheet.name}'!A1"
        link.font = Font(color="0563C1", underline="single")
        summary.cell(row=row, column=2, value=f"{len(results[sheet.name].rows)} rows")
        if sheet.note:
            summary.cell(row=row, column=3, value=sheet.note)
    summary.column_dimensions["A"].width = 34
    summary.column_dimensions["B"].width = 22
    summary.column_dimensions["C"].width = 60
    summary.page_setup.orientation = "landscape"
    summary.sheet_properties.pageSetUpPr.fitToPage = True
    summary.page_setup.fitToWidth, summary.page_setup.fitToHeight = 1, 0

    for sheet in spec.sheets:
        ws = wb.create_sheet(sheet.name)
        res = results[sheet.name]
        last, ncols = _write_table(ws, res, sheet)
        _totals(ws, res, sheet, last)
        _highlights(ws, res, sheet, last)
        _chart(ws, res, sheet, last, ncols)

    notes = wb.create_sheet("Data notes")
    notes.append(["Source table", "File", "Rows", "Columns", "Values cleaned", "Renamed headers"])
    for t in tables:
        notes.append([t.name, Path(t.source).name, t.rows, ", ".join(f"{c} {k}" for c, k in t.columns.items()),
                      t.cleaned, "; ".join(f"{a} -> {b}" for a, b in t.renamed.items())])
    notes.append([])
    notes.append(["Sheet", "Rows", "Query"])
    for sheet in spec.sheets:
        notes.append([sheet.name, len(results[sheet.name].rows), " ".join(sheet.query.split())])
    if warnings:
        notes.append([])
        notes.append(["Warnings"])
        for w in warnings:
            notes.append([w])
    notes.append([])
    notes.append([f"Built by xlreport {__version__}"])
    for r in (1, len(tables) + 3):
        for c in notes[r]:
            c.font = Font(bold=True)
    notes.column_dimensions["A"].width = 24
    notes.column_dimensions["B"].width = 24
    notes.column_dimensions["D"].width = 80

    wb.properties.creator = "xlreport"
    wb.properties.title = spec.title
    wb.properties.created = wb.properties.modified = as_of
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return report
