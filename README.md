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
Added / Updated / Deleted detail underneath (in HTML, only one query's
detail is open at a time). In the Updated table, changed cells show the old
value struck through next to the new value, in the same cell. Both reports
also support a manual validation sign-off workflow -- check off each row as
you review it and watch sections, queries, and an overall banner turn green
as everything is confirmed (see "Manual validation sign-off" below).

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

## Parameterizing queries (optional, run one query for several inputs)

If a query's `WHERE` clause needs to be exercised against several different
values -- a region, a date range, a customer tier -- write it once with
`{{Placeholder}}` tokens and list the input sets to run it with. Each input
set runs as its own separate query and gets its own separate row and detail
block in the report (e.g. `orders_by_day [RegionId=1]`,
`orders_by_day [RegionId=2]`), so a mismatch in one input doesn't get
averaged away or hidden by the others.

```sql
-- queries/orders_by_day.sql
SELECT OrderId, CustomerId, Amount
FROM Orders
WHERE RegionId = {{RegionId}} AND Status = {{Status}}
```

**`params.json`** (or any file passed via `--params-file`) maps query name to
a list of parameter-set objects:

```json
{
  "orders_by_day": [
    { "RegionId": 1, "Status": "Active" },
    { "RegionId": 2, "Status": "Active" }
  ]
}
```

Copy `params.example.json` to `params.json` and edit it; it's picked up
automatically if present. A query not listed (or listed with an empty list)
runs once, unsubstituted, exactly as before -- parameterizing is entirely
opt-in per query.

Values are substituted as SQL literals: numbers unquoted, strings
single-quoted (with any embedded `'` doubled automatically, so you don't
need to escape it yourself), `null` becomes `NULL`, and a JSON array becomes
a comma-separated list -- handy for `WHERE RegionId IN ({{RegionIds}})` with
`"RegionIds": [1, 2, 3]`.

For a one-off test of a single query via `--file`, without editing
`params.json`:

```bash
python compare_sql.py --config config.json --file queries/orders_by_day.sql \
    --param RegionId=1 --param Status=Active
```

`--param` requires `--file` and overrides whatever `params.json` says for
that query, running it once with just the given values.

The report's "Query" section (in each detail block) shows the exact SQL that
ran, values already substituted in -- so you can always see precisely what
was executed for that row.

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

A query entry can also be an object instead of a plain list, if you also
want that query cross-checked against a changed-rows table (see the next
section) with a key name that differs from the changed-rows table's:

```json
{
  "orders_by_day": {
    "key": ["OrderId"],
    "changed_rows_map": {"OrderId": "SourceOrderId"}
  }
}
```

`"key"` may be omitted entirely for a multiset-mode query that still wants
`changed_rows_map` cross-referencing on its Added/Deleted rows.

**2. `--key` on the command line** — for a one-off run of a single query
via `--file`, without editing the keys file:

```bash
python compare_sql.py --config config.json --file queries/sample_query.sql --key CustomerId
python compare_sql.py --config config.json --file queries/orders.sql --key OrderDate,Region
```

`--key` requires `--file` (a key applies to one query) and overrides
whatever `keys.json` says for that query, if anything.

## Validating that a mismatch matches a requirement (optional)

When you have a requirement describing changes that were *supposed* to be
made in PPE, you can list those expected changes and the script will check
every Added/Updated/Deleted item it finds against them -- so a MISMATCH
result doesn't automatically mean something's wrong, it means "here's what
differs, and here's whether that's the change you asked for."

Each observed difference is tagged:

- **Expected** (green) -- matches something in the requirement. Shown with
  the reason/ticket you gave it.
- **Unexpected** (red) -- doesn't match anything in the requirement. Needs
  investigation -- could be a bug, a side effect, or drift unrelated to the
  requirement.

And the reverse is checked too -- **missing expected changes**: something
the requirement said should happen, but wasn't observed in the diff at all
(the deployment may not have taken effect, or the requirement doesn't match
what's actually in the query results).

**`expectations.json`** (or any file passed via `--expectations-file`) maps
query name to a list of expected changes. Copy `expectations.example.json`
to `expectations.json` and edit it; it's picked up automatically if
present. Three types:

```json
{
  "sample_query": [
    {
      "type": "update",
      "key": {"CustomerId": 5},
      "column": "Amount",
      "from": 20,
      "to": 99,
      "reason": "JIRA-123: Q3 pricing adjustment"
    },
    {
      "type": "add",
      "match": {"Region": "APAC"},
      "reason": "JIRA-124: new APAC region rollout"
    },
    {
      "type": "delete",
      "match": {"Status": "Deprecated"},
      "reason": "JIRA-125: cleanup of deprecated customers"
    }
  ]
}
```

- `type: "update"` needs a query run in **keyed mode** (it checks a specific
  column's before/after value for a specific key) -- against a multiset-mode
  query it's reported as "not applicable" rather than silently ignored.
- `type: "add"` / `"delete"` use `match` -- a partial set of column values
  that identifies the row(s); works in either mode.
- `reason` is free text (a ticket ID, a one-line explanation) shown
  alongside the Expected tag so you know *why* it's expected.

In the report: the Summary table gets a **Validation** column
("All validated" / "N unexpected, M missing" / "Not checked" for queries
with no expectations listed). Added/Deleted tables get an extra Validation
badge + reason per row. The Updated table's changed cells turn green
(Expected) or red (Unexpected), with the reason as a tooltip in HTML or a
cell comment in Excel. Queries with unmet expectations get an extra
"Missing expected changes" section listing what wasn't observed and why
(not found at all, found with a different value than expected, found as a
whole added/deleted row instead of a column update, or not applicable to a
multiset-mode query).

If you have the actual requirement text or ticket, share it and it can be
translated into this format directly.

## Validating against a changed-rows table (alternative to expectations.json)

If instead of hand-listing expected changes you have (or can write) a single
query -- a join across a few tables -- that returns the actual rows a
deployment touched, point the script at that instead. It's simpler: no
per-row JSON authoring, and it's the *actual* record of what changed rather
than a manually maintained list that can drift out of date.

```bash
cp changed_rows.example.sql changed_rows.sql   # edit with your real query
python compare_sql.py --config config.json --changed-rows-key CustomerId
```

How it works:

1. **`changed_rows.sql`** (or `--changed-rows-file`) is run once, by default
   against PPE (`--changed-rows-env prod` to run it against Prod instead).
2. **`--changed-rows-key`** names the column(s) in that result that identify
   a changed entity, e.g. `--changed-rows-key CustomerId` or a composite
   `--changed-rows-key CustomerId,Region`.
3. **`--changed-rows-reason-column`** (optional) names a column in that
   result -- a ticket ID, change-type, description -- shown as the "reason"
   next to every Expected tag, same as `expectations.json`'s `reason`.
4. Every compare query's Added/Updated/Deleted diff is then cross-checked:
   if a query's key column has the *same name* in the changed-rows result,
   it's auto-matched; if the names differ, add `changed_rows_map` to that
   query's entry in `keys.json` (see above) or pass `--changed-rows-map
   LocalColumn=ChangedRowsColumn` for a single `--file` run. A query with no
   key at all can still be checked on its Added/Deleted rows by giving it a
   `changed_rows_map` without a `"key"`.

This uses the exact same Expected/Unexpected tagging as `expectations.json`
-- they're additive, so you can use one or both together (a diff item only
needs to match *either* source to count as Expected).

One extra thing you get here that `expectations.json` doesn't give you
automatically: a top-level **changed-rows coverage** section (before the
per-query list) showing how many of the changed-rows table's claimed
changes were actually observed in at least one query's diff, and listing
any that weren't -- useful for catching a change that didn't fully deploy,
or a query that should exist but doesn't yet cover that data.

**Note:** the changed-rows table only tells us *which row* changed, not
*which column*. So for an Updated row, if its key matches the changed-rows
table, every changed column on that row is marked Expected -- if a row
happens to have an unrelated column also change at the same time, that
would currently be marked Expected too. `expectations.json`'s `type:
"update"` entries are more precise here (they check a specific column's
before/after value) if you need that level of rigor for a particular query.

## Manual validation sign-off (optional)

On top of the automatic Expected/Unexpected tagging above, you can manually
review each Added/Updated/Deleted row yourself and mark it validated --
useful when you want a human checkpoint before calling a deployment good,
regardless of whether `expectations.json`/changed-rows checking is set up.

- **In the HTML report**: every row gets a "Reviewed" checkbox. Checking it
  turns that row green; once every row in a section (Added/Updated/Deleted)
  is checked, the section heading turns green; once every section for a
  query is checked, that query's summary row turns green; once everything
  in the whole report is checked, the banner at the top turns green too.
  Click **Save validation** to download a `validated.json` of everything
  currently checked. Click **Load validation** to re-check rows from a
  previously saved `validated.json` (e.g. after re-running the script and
  regenerating the report -- matching is by row identity, not row position).
- **In the Excel report**: every row gets a **Validated?** dropdown
  (Pending/Validated) instead of a checkbox. The section headings, each
  query's **Reviewed** column, and the banner at the top of the sheet are
  all live formulas (`COUNTIF` over the dropdown cells) with conditional
  formatting -- they turn green automatically as you set dropdowns to
  Validated, recalculating in Excel itself with no macro involved.
- **`--validated-file`** (default: `validated.json` if it exists in the
  working directory) pre-marks rows as validated in a *new* run, using a
  `validated.json` you previously saved from the HTML report (or hand-wrote
  in the same `{"validated_ids": [...]}` format). This is how sign-off
  persists across re-runs: validate once in the HTML report, save it, pass
  it back in next time.

```bash
python compare_sql.py --config config.json --validated-file validated.json
```

Row identity for matching is `<query>::<added|updated|deleted>::<key/id
columns and values>` -- stable across re-runs as long as the row's key (or,
in multiset mode, its own column values) doesn't change. If a query's
result columns change entirely, previously validated rows for it won't
match and will show as Pending again.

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

# Run a query once per input set from params.json, each reported separately
python compare_sql.py --config config.json --params-file params.json

# Single-query test with one explicit parameter set
python compare_sql.py --config config.json --file queries/orders_by_day.sql --param RegionId=1

# Validate mismatches against a requirement's expected changes (manual JSON)
python compare_sql.py --config config.json --expectations-file expectations.json

# Validate mismatches against a changed-rows table (see changed_rows.example.sql)
python compare_sql.py --config config.json --changed-rows-key CustomerId
python compare_sql.py --config config.json --changed-rows-file changed_rows.sql \
    --changed-rows-key CustomerId --changed-rows-reason-column ChangeReason --changed-rows-env ppe

# Single-query run with an explicit changed-rows column mapping
python compare_sql.py --config config.json --file queries/orders.sql --key OrderId \
    --changed-rows-map OrderId=SourceOrderId

# Re-run with previously saved manual sign-off pre-applied
python compare_sql.py --config config.json --validated-file validated.json
```

`--format` accepts `excel`, `html`, or `both` (default `both`).

Reports are written to `reports/comparison_report_<timestamp>.xlsx` and
`.html`. If a changed-rows table was used, both reports open with a
**changed-rows coverage** section above the per-query list.

### HTML report

- An overall status banner sits at the top ("all N difference(s) manually
  validated" / "N / M validated -- pending review"), followed by **Save
  validation** / **Load validation** buttons (see Manual validation above).
- A summary table (one row per query: status, mode, key columns, row
  counts, Added/Updated/Deleted counts, Validation status, Reviewed
  progress) is the only thing visible below that on load. A fully-reviewed
  query's row is tinted green in the Reviewed column.
- Click a query's row to expand its detail block below the table (only one
  query's detail block is open at a time -- opening another closes the
  previous one).
- Inside each detail block, **Added**, **Updated**, and **Deleted** are
  separate collapsible sections (native disclosure widgets — click the
  heading to collapse/expand each one independently). A section's heading
  turns green with a checkmark once every row inside it is checked
  Reviewed.
- The **Updated** section (keyed queries only) is a single table with every
  column. Unchanged cells show the value as-is; changed cells show the old
  value struck through in red next to the new value in green, in the same
  cell. Rows with a non-unique key get a separate "Non-unique keys" warning
  section (their differing rows are still folded into Added/Deleted).

### Excel report

Everything lives on one sheet ("Report"). A live banner near the top (row 2)
shows overall manual-validation status via formula, recalculating as you
edit dropdowns. Each query gets a single summary row (always visible, with
a **Reviewed** column showing a live "X / Y" formula), immediately followed
by its Added/Updated/Deleted detail rows as a native Excel row group —
collapsed by default, expandable via the +/- controls in the row-header
gutter on the left, with a second level of nesting so Added/Updated/Deleted
can each be expanded independently once the query group itself is open. The
Updated table uses Excel rich text so a changed cell shows the
struck-through old value and the colored new value together in one cell,
matching the HTML report. Every Added/Updated/Deleted row also gets a
**Validated?** dropdown (Pending/Validated, see Manual validation above);
section headings, the per-query Reviewed cell, and the top banner all turn
green via conditional formatting once every dropdown in their scope is set
to Validated.

The script exits with code `2` if any query mismatched or errored, `0` if
everything matched — useful for CI/scheduled runs.

## Trade-off in multiset mode

Without a key, a changed value in an otherwise-identical row can't be
reported as "this cell changed from X to Y" — there's no key to say the two
rows are "the same" row. Instead you'll see one Deleted row and a separate
Added row, and you'll need to eyeball that they're likely the same logical
record. Add a key for that query (via `keys.json` or `--key`) to get
precise Updated diffs instead.
