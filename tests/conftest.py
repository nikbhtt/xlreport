from pathlib import Path

import pytest

EXAMPLES = Path(__file__).resolve().parent.parent / "examples"


@pytest.fixture
def project(tmp_path):
    """Write a small CSV plus a spec, return a helper that builds it."""
    (tmp_path / "sales.csv").write_text(
        "Region,Month,Revenue,Target\n"
        "North,2026-11,\"1,20,000\",\"1,00,000\"\n"
        "South,2026-11,\"₹85,500.50\",\"1,00,000\"\n"
        "East,2026-11,40000,\"50,000\"\n"
        "North,2026-10,99999,\"1,00,000\"\n", encoding="utf-8")

    def write_spec(body: str) -> Path:
        p = tmp_path / "spec.yml"
        p.write_text(body, encoding="utf-8")
        return p
    return tmp_path, write_spec


BASIC = """
title: Test report
params: {month: "2026-11"}
sources: {sales: sales.csv}
kpis:
  - {label: Revenue, format: inr, query: "SELECT SUM(revenue) FROM sales WHERE month = :month"}
sheets:
  - name: By region
    query: |
      SELECT region, revenue, target, ROUND(revenue * 1.0 / target, 4) AS attainment
      FROM sales WHERE month = :month ORDER BY region
    formats: {revenue: inr, target: inr, attainment: percent}
    totals: [revenue, target]
    highlight: [{column: attainment, op: "<", value: 0.9, color: red}]
    chart: {type: column, x: region, y: [revenue, target]}
"""
