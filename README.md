# xlreport

Build formatted, multi-sheet Excel reports from CSV exports or a SQLite database. You describe the report once in a short YAML file, with SQL per sheet, and xlreport writes the workbook that people expect to receive:

- a Summary sheet with KPIs and links to each sheet;
- formatted tables with live `=SUM()` totals;
- red and green highlights;
- native Excel charts;
- a Data notes sheet that says exactly where every number came from.

## The problem

Many teams still build the same Excel pack by hand every week or month. Someone pastes exports into a template, drags formulas, fixes number formats and re-draws the charts. It takes an hour or more, it breaks when a column moves, and nobody can say afterwards which file the numbers came from.

Exports also arrive messy: `₹1,23,456.00` with Indian digit grouping, `(1,200.00)` for negatives, `N/A` in number columns and headers like `Unit Price`. xlreport cleans these on load and records what it changed.

## Quick start

```bash
pip install git+https://github.com/nikbhtt/xlreport
xlreport check examples/monthly-sales.yml                       # validate the spec and run every query
xlreport build examples/monthly-sales.yml --out sales.xlsx      # write the workbook
xlreport build examples/monthly-sales.yml --out oct.xlsx --param month=2026-10
```

The bundled example is a monthly sales pack for a synthetic distributor. It has 107 order lines and 4 regional targets, and builds 4 sheets plus Summary and Data notes:

- revenue against target with attainment highlights and a column chart;
- top 10 customers;
- a daily trend line;
- the order lines themselves.

## The spec

```yaml
title: Monthly sales report
params: {month: "2026-11"}             # default for :month, override with --param
sources:
  orders: data/orders.csv               # each CSV becomes a SQL table
  targets: data/targets.csv
  # erp: {sqlite: erp.db}               # or attach a SQLite file (read-only), query erp.<table>
kpis:
  - {label: Net revenue, format: inr, query: "SELECT SUM(qty * unit_price) FROM orders WHERE substr(order_date,1,7) = :month"}
sheets:
  - name: By region
    query: |
      SELECT region, SUM(qty * unit_price) AS net_revenue, ...
    formats: {net_revenue: inr, attainment: percent}
    totals: [net_revenue]
    highlight:
      - {column: attainment, op: "<", value: 0.9, color: red}
    chart: {type: column, x: region, y: [net_revenue, target], title: Revenue vs target}
```

| Key | Meaning |
| --- | --- |
| `sources` | Table name to `csv` (with optional `delimiter`, `encoding`) or `sqlite`. |
| `params` | Defaults for `:name` placeholders. They are bound as SQL parameters, never pasted into the SQL. |
| `kpis` | Single-value queries shown on the Summary sheet. |
| `formats` | `int`, `number`, `inr` (lakh/crore grouping), `usd`, `percent`, `date`, `text`. ISO date text becomes a real Excel date. |
| `totals` | Columns that get a `=SUM()` row, so totals stay live if someone edits a value. |
| `highlight` | Conditional formatting: `op` is one of `< <= > >= == !=`, `color` one of `red amber green blue`. |
| `chart` | `column`, `bar`, `line` or `pie`, with `x` and one or more `y` columns. |

## How it works

1. **Load.** Each CSV is read into an in-memory SQLite table.
   - Headers become safe column names: `Unit Price` becomes `unit_price`, and duplicates get `_2`.
   - Each column is typed INTEGER, REAL or TEXT from its values. Currency signs, Indian and western digit grouping, accounting negatives and `%` are understood, and `N/A`, `-` and blanks become nulls.
2. **Validate.** Every column used by `formats`, `totals`, `highlight` or `chart` must exist in the query result. If one doesn't, the error lists the columns that do exist.
3. **Query safely.** Queries must be one `SELECT` or `WITH` statement. A SQLite authorizer also denies inserts, updates, deletes, DDL, `ATTACH` and `PRAGMA` while report queries run, so a spec can never change the source data. Attached databases are opened read-only.
4. **Write.** The workbook is written with openpyxl. Header styling, freeze panes, filters, column widths sized to the formatted values, print setup, formula totals, conditional formatting and native charts are all set. The Data notes sheet lists each source, its row count, its column types, how many values were cleaned and which headers were renamed, plus every sheet's SQL.

## Design choices

- **SQL, not a home-made DSL.** Analysts already know SQL, and SQLite handles joins, CTEs and window functions. The YAML only describes presentation.
- **Formulas for totals.** A pasted number goes stale when someone corrects a cell. A `=SUM()` doesn't.
- **Traceability.** The Data notes sheet makes the workbook self-explaining for whoever receives it.
- **Repeatable runs.** `--as-of` pins the timestamp on the Summary sheet and in the file properties, so a scheduled job can be re-run for a past period.

## Commands and exit codes

- `xlreport check SPEC [--param k=v]` validates the spec and runs every query without writing a file.
- `xlreport build SPEC --out FILE [--param k=v] [--as-of 2026-12-01]` writes the workbook.

Exit code `0` means ok. `2` means a spec, data or SQL error; the message names the sheet and the problem.

## Tests

```bash
pip install -e ".[dev]" && pytest -q
```

There are 25 tests. They cover:

- type inference and cleaning of messy numbers;
- header renaming;
- the workbook layout: formats, formula totals, freeze panes, filters, conditional formatting and charts;
- parameter overrides;
- column validation errors;
- the read-only guard on queries;
- spec validation;
- SQLite sources and date conversion;
- a hand-calculated check of the example's net revenue;
- CLI exit codes.

The example data is synthetic.

## License

MIT
