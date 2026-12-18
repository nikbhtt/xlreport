from datetime import date, datetime

import pytest
from openpyxl import load_workbook

from tests.conftest import BASIC, EXAMPLES
from xlreport.build import build
from xlreport.spec import SpecError, load_spec, parse_spec


def test_workbook_layout_formats_totals_and_chart(project):
    root, write = project
    out = root / "r.xlsx"
    r = build(load_spec(write(BASIC)), out, as_of=datetime(2026, 12, 1, 9, 0))
    assert r.kpis == {"Revenue": 245500.5}
    wb = load_workbook(out)
    assert wb.sheetnames == ["Summary", "By region", "Data notes"]
    ws = wb["By region"]
    assert [c.value for c in ws[1]] == ["region", "revenue", "target", "attainment"]
    assert [c.value for c in ws[2]] == ["East", 40000, 50000, 0.8]
    assert ws["A5"].value == "Total" and ws["B5"].value == "=SUM(B2:B4)" and ws["D5"].value is None
    assert ws["D2"].number_format == "0.0%" and "₹" in ws["B3"].number_format
    assert ws.freeze_panes == "A2" and ws.auto_filter.ref == "A1:D4"
    rules = [rule for cf in ws.conditional_formatting for rule in cf.rules]
    assert len(rules) == 1 and rules[0].operator == "lessThan" and rules[0].formula == ["0.9"]
    assert len(ws._charts) == 1
    summary = wb["Summary"]
    assert summary["A2"].value == "As of 2026-12-01 09:00:00"
    assert wb.properties.created == datetime(2026, 12, 1, 9, 0)


def test_cli_params_override_spec_defaults(project):
    root, write = project
    r = build(load_spec(write(BASIC)), None, {"month": "2026-10"})
    assert r.sheet_rows == {"By region": 1} and r.kpis["Revenue"] == 99999


def test_unknown_columns_are_reported_with_what_is_available(project):
    root, write = project
    spec = write(BASIC.replace("totals: [revenue, target]", "totals: [revenue, margin]"))
    with pytest.raises(SpecError, match=r"margin not in query result; available: region, revenue, target, attainment"):
        build(load_spec(spec), None)


def test_queries_cannot_change_data(project):
    root, write = project
    for bad in ("DELETE FROM sales", "SELECT 1; DROP TABLE sales",
                "WITH x AS (SELECT 1) INSERT INTO sales SELECT * FROM sales"):
        spec = write(BASIC.replace("SELECT region, revenue", "SELECT region, revenue").replace(
            "query: \"SELECT SUM(revenue) FROM sales WHERE month = :month\"", f"query: \"{bad}\""))
        with pytest.raises(SpecError):
            build(load_spec(spec), None)


@pytest.mark.parametrize("patch,message", [
    ({"sheets": [{"name": "A" * 32, "query": "SELECT 1"}]}, "31 characters"),
    ({"sheets": [{"name": "Summary", "query": "SELECT 1"}]}, "reserved"),
    ({"sheets": [{"name": "S", "query": "SELECT 1", "formats": {"a": "money"}}]}, "unknown format"),
    ({"sheets": [{"name": "S", "query": "SELECT 1", "colour": "red"}]}, "unknown key"),
    ({"sheets": [{"name": "S", "query": "SELECT 1", "chart": {"type": "radar", "x": "a", "y": "b"}}]}, "chart type"),
    ({"sources": {"t": {"csv": "a.csv", "sqlite": "b.db"}}}, "exactly one"),
])
def test_spec_validation(patch, message):
    data = {"sources": {"t": "a.csv"}, "sheets": [{"name": "S", "query": "SELECT 1"}], **patch}
    with pytest.raises(SpecError, match=message):
        parse_spec(data)


def test_sqlite_source_is_attached_read_only(tmp_path):
    import sqlite3
    db = tmp_path / "shop.db"
    with sqlite3.connect(db) as c:
        c.execute("CREATE TABLE invoices (id INTEGER, due TEXT, amount REAL)")
        c.executemany("INSERT INTO invoices VALUES (?,?,?)", [(1, "2026-12-01", 500.0), (2, "2026-12-15", 750.0)])
    spec = tmp_path / "s.yml"
    spec.write_text("""
sources: {erp: {sqlite: shop.db}}
sheets:
  - name: Due
    query: SELECT id, due, amount FROM erp.invoices ORDER BY due
    formats: {due: date, amount: number}
    totals: [amount]
""")
    out = tmp_path / "due.xlsx"
    build(load_spec(spec), out)
    ws = load_workbook(out)["Due"]
    assert ws["B2"].value.date() == date(2026, 12, 1)  # ISO text becomes a real Excel date
    assert ws["C4"].value == "=SUM(C2:C3)"


def test_bundled_example_matches_hand_calculation():
    import csv
    r = build(load_spec(EXAMPLES / "monthly-sales.yml"), None)
    total = 0.0
    with (EXAMPLES / "data" / "orders.csv").open(encoding="utf-8") as fh:
        for row in csv.DictReader(fh):
            if row["Order Date"].startswith("2026-11"):
                price = float(row["Unit Price"].replace("₹", "").replace(",", ""))
                total += int(row["Qty"]) * price * (1 - float(row["Discount %"]) / 100)
    assert r.kpis["Net revenue"] == pytest.approx(round(total, 2))
    assert r.sheet_rows == {"By region": 4, "Top customers": 10, "Daily trend": 30, "Order lines": 101}
