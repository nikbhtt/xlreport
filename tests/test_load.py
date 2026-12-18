import sqlite3

import pytest

from xlreport.load import convert, infer_type, load_csv, safe_name


@pytest.mark.parametrize("values,kind", [
    (["1", "2", "-3"], "INTEGER"),
    (["1,20,000", "4,500", "₹2,50,000"], "INTEGER"),          # Indian and western grouping, rupee sign
    (["1.5", "2", "$1,234.50"], "REAL"),
    (["(1,200.00)", "300"], "REAL"),                           # accounting negative
    (["12%", "7.5%"], "REAL"),
    (["10", "N/A", ""], "INTEGER"),                            # blanks and N/A are nulls, not text
    (["SO-1", "2"], "TEXT"),
    (["2026-11-01"], "TEXT"),
    (["", "-"], "TEXT"),
])
def test_type_inference(values, kind):
    assert infer_type(values) == kind


def test_conversion_of_messy_numbers():
    assert convert("₹1,23,456.75", "REAL") == 123456.75
    assert convert("(1,200.00)", "REAL") == -1200.0
    assert convert("n/a", "INTEGER") is None
    assert convert("  Pune ", "TEXT") == "Pune"


def test_load_csv_renames_headers_and_counts_cleaning(tmp_path):
    p = tmp_path / "o.csv"
    p.write_text("Order ID,Unit Price,Unit Price,2025 Sales\nA1,\"1,000\",5,7\nA2,250,6\n\n", encoding="utf-8")
    conn = sqlite3.connect(":memory:")
    info = load_csv(conn, "orders", p)
    assert list(info.columns) == ["order_id", "unit_price", "unit_price_2", "_2025_sales"]
    assert info.columns["unit_price"] == "INTEGER"
    assert info.rows == 2 and info.cleaned == 1
    assert any("different number of fields" in n for n in info.notes)
    assert conn.execute("SELECT SUM(unit_price) FROM orders").fetchone()[0] == 1250
    assert conn.execute("SELECT _2025_sales FROM orders WHERE order_id='A2'").fetchone()[0] is None


def test_safe_name_rejects_empty():
    with pytest.raises(ValueError):
        safe_name("%%")
