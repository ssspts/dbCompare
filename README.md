# SQL Server Prod vs PPE Comparison

Runs `.sql` query files against a Prod and a PPE SQL Server instance and
compares the results, writing an Excel + HTML diff report. PPE is treated as
the "changed" side relative to Prod:

- **Added** — present in PPE, not in Prod
- **Deleted** — present in Prod, not in PPE (i.e. removed from PPE)
- **Updated** — same record on both sides, but one or more column values
  differ (keyed mode only — see below)

Both reports show only a one-line summary per query at first. Click a query
row (HTML) or use the row-group +/- in the left margin (Excel) to expand its
Added / Updated / Deleted detail underneath. In the Updated table, changed
cells show the old value struck through next to the new value, in the same
cell.

Two comparison modes, chosen per query:

- **Keyed** — precise column-level diff. Used when a key (one column or a
  combination) is known for a query, via `keys.json` or `--key`. Reports
  exactly which column changed, e.g. `Amount: 10 -> 12` for `CustomerId=5`.
- **Multiset** (default) — used when no key is known for a query. Compares
  full rows as an order-independent set; no `ORDER BY` or primary key
  needed. There's no "Updated" in this mode — a changed value shows up as
  one Deleted row + one Added row rather than a precise diff, since there's
  no key to pair them.

## Requirements

- Python 3.9+
- Microsoft ODBC Driver 17 or 18 for SQL Server installed on the machine that
  runs this script
- Network/VPN access to both the Prod and PPE SQL Server instances
- A Windows account with read access to both databases (the script uses
  integrated/Windows authentication — `Trusted_Connection=yes` — with
  `Encrypt=yes` and `TrustServerCertificate=yes`, matching your org's
  connection policy)

This must run on a machine that can actually reach your Prod/PPE servers
(e.g. your workstation or a jump box) — it will not work from an isolated
sandbox with no network path to those servers.

## Setup

```bash
pip install -r requirements.txt
cp config.example.json config.json
```

Edit `config.json` with your real server names, ports, and database names:

```json
{
  "driver": "ODBC Driver 18 for SQL Server",
  "prod": { "label": "Prod", "server": "...", "port": 1433, "database": "..." },
  "ppe":  { "label": "PPE",  "server": "...", "port": 1433, "database": "..." }
}
```

## Adding queries

Drop `.sql` files into `queries/`. Each file is run as-is against both
environments.

## Specifying keys (optional, enables precise column-level diffs)

If a query has a column (or combination of columns) that's effectively
unique per row — even if it's not formally declared a primary key — tell
the script about it and it'll do key-based reconciliation instead of the
full-row multiset comparison. Two ways to specify keys:

**1. `keys.json`** (or any file passed via `--keys-file`) — maps query name
(the `.sql` filename without extension) to key column(s), applies across a
whole run:

```json
{
  "sample_query": ["CustomerId"],
  "daily_totals": "OrderDate,Region"
}
```

Copy `keys.example.json` to `keys.json` and edit it; it's picked up
automatically if present, or point to it explicitly with `--keys-file`.
Any query not listed falls back to multiset comparison — you don't need to
list every query.

**2. `--key` on the command line** — for a one-off run of a single query
via `--file`, without editing the keys file:

```bash
python compare_sql.py --config config.json --file queries/sample_query.sql --key CustomerId
python compare_sql.py --config config.json --file queries/orders.sql --key OrderDate,Region
```

`--key` requires `--file` (a key applies to one query) and overrides
whatever `keys.json` says for that query, if anything.

## Running

```bash
# Run every .sql file in queries/ (uses keys.json if present, multiset otherwise)
python compare_sql.py --config config.json

# Run a single query file
python compare_sql.py --config config.json --file queries/sample_query.sql

# Run a single query file with an explicit key
python compare_sql.py --config config.json --file queries/sample_query.sql --key CustomerId

# Use a specific keys file
python compare_sql.py --config config.json --keys-file keys.json

# Custom queries dir / output dir / report format
python compare_sql.py --config config.json --queries-dir my_queries --output-dir out --format excel
```

`--format` accepts `excel`, `html`, or `both` (default `both`).

Reports are written to `reports/comparison_report_<timestamp>.xlsx` and
`.html`.

### HTML report

- A summary table (one row per query: status, mode, key columns, row
  counts, Added/Updated/Deleted counts) is the only thing visible on load.
- Click a query's row to expand its detail block below the table.
- Inside each detail block, **Added**, **Updated**, and **Deleted** are
  separate collapsible sections (native disclosure widgets — click the
  heading to collapse/expand each one independently).
- The **Updated** section (keyed queries only) is a single table with every
  column. Unchanged cells show the value as-is; changed cells show the old
  value struck through in red next to the new value in green, in the same
  cell. Rows with a non-unique key get a separate "Non-unique keys" warning
  section (their differing rows are still folded into Added/Deleted).

### Excel report

Everything lives on one sheet ("Report"). Each query gets a single summary
row (always visible), immediately followed by its Added/Updated/Deleted
detail rows as a native Excel row group — collapsed by default, expandable
via the +/- controls in the row-header gutter on the left, with a second
level of nesting so Added/Updated/Deleted can each be expanded independently
once the query group itself is open. The Updated table uses Excel rich text
so a changed cell shows the struck-through old value and the colored new
value together in one cell, matching the HTML report.

The script exits with code `2` if any query mismatched or errored, `0` if
everything matched — useful for CI/scheduled runs.

## Trade-off in multiset mode

Without a key, a changed value in an otherwise-identical row can't be
reported as "this cell changed from X to Y" — there's no key to say the two
rows are "the same" row. Instead you'll see one Deleted row and a separate
Added row, and you'll need to eyeball that they're likely the same logical
record. Add a key for that query (via `keys.json` or `--key`) to get
precise Updated diffs instead.
