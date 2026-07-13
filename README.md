# SQL Server Prod vs PPE Comparison

Runs `.sql` query files against a Prod and a PPE SQL Server instance and
compares the results, writing an Excel + HTML diff report.

Two comparison modes, chosen per query:

- **Keyed** — precise column-level diff. Used when a key (one column or a
  combination) is known for a query, via `keys.json` or `--key`. Reports
  exactly which column changed, e.g. `Amount: 10 -> 12` for `CustomerId=5`.
- **Multiset** (default) — used when no key is known for a query. Compares
  full rows as an order-independent set; no `ORDER BY` or primary key
  needed. A changed value shows up as one row "only in Prod" + one "only in
  PPE" rather than a precise diff, since there's no key to pair them.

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
`.html`, containing:

- **Summary** — per-query status (MATCH / MISMATCH / ERROR), comparison
  mode, key columns used (if any), row counts, and a total difference count.
- **Per-query detail**:
  - *Keyed queries* — rows whose key exists only in Prod, rows whose key
    exists only in PPE, and a column-level mismatch table (key, column,
    Prod value, PPE value) for keys present on both sides. If a "key"
    turns out to repeat within a side (not actually unique), those rows
    are flagged separately and compared as a mini multiset.
  - *Multiset queries* — full rows found only in Prod and only in PPE, with
    an `_occurrences` column for duplicate rows.

The script exits with code `2` if any query mismatched or errored, `0` if
everything matched — useful for CI/scheduled runs.

## Trade-off in multiset mode

Without a key, a changed value in an otherwise-identical row can't be
reported as "this cell changed from X to Y" — there's no key to say the two
rows are "the same" row. Instead you'll see one row only-in-Prod and a
different row only-in-PPE, and you'll need to eyeball that they're likely
the same logical record. Add a key for that query (via `keys.json` or
`--key`) to get precise column-level diffs instead.
