#!/usr/bin/env python3
"""
compare_sql.py

Connects to a Prod and a PPE SQL Server instance (Windows/Integrated auth,
Encrypt + TrustServerCertificate enabled), runs one or more .sql query files
against both, and compares the results, writing an Excel + HTML diff report.

Two comparison modes, chosen per-query:

  * Keyed (precise column-level diff) -- used when key column(s) are known
    for a query, either from a --keys-file JSON mapping or a --key CLI
    argument. Rows are matched by key, so a changed value is reported as
    "column X changed from A to B" for that key.

  * Multiset (order/key-independent, the default) -- used when no key is
    known for a query. Full rows are compared as a bag: a row matches if the
    same combination of values appears the same number of times on both
    sides, regardless of order. A changed value in a row shows up as one row
    "only in Prod" and one "only in PPE" rather than a precise diff, since
    there's no key to say the two rows are "the same" record.

Usage:
    # Run every .sql file in ./queries against Prod/PPE (multiset mode
    # unless a query is listed in keys.json)
    python compare_sql.py --config config.json

    # Run a single query file
    python compare_sql.py --config config.json --file queries/daily_totals.sql

    # Run a single query file with an explicit key (keyed mode for just this run)
    python compare_sql.py --config config.json --file queries/daily_totals.sql --key CustomerId
    python compare_sql.py --config config.json --file queries/orders.sql --key OrderDate,Region

    # Use a keys file to set keys for many queries at once (see keys.example.json)
    python compare_sql.py --config config.json --keys-file keys.json

    # Custom queries directory / output directory / report format
    python compare_sql.py --config config.json --queries-dir my_queries --output-dir out --format excel
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import sys
import traceback
from collections import Counter
from pathlib import Path

import pandas as pd

try:
    import pyodbc
except ImportError:
    pyodbc = None  # only required when actually connecting to SQL Server


# --------------------------------------------------------------------------
# Connection helpers
# --------------------------------------------------------------------------

def build_connection_string(env_cfg: dict, driver: str) -> str:
    """Build an ODBC connection string using Windows (trusted) auth with
    Encrypt and TrustServerCertificate forced on, per corporate policy."""
    server = env_cfg["server"]
    if env_cfg.get("port"):
        server = f"{server},{env_cfg['port']}"

    parts = [
        f"DRIVER={{{driver}}}",
        f"SERVER={server}",
        f"DATABASE={env_cfg['database']}",
        "Trusted_Connection=yes",
        "Encrypt=yes",
        "TrustServerCertificate=yes",
    ]
    return ";".join(parts) + ";"


def run_query(conn_str: str, sql: str) -> pd.DataFrame:
    if pyodbc is None:
        raise RuntimeError(
            "pyodbc is not installed. Run: pip install pyodbc "
            "(and make sure the Microsoft ODBC Driver for SQL Server is installed)."
        )
    with pyodbc.connect(conn_str) as conn:
        return pd.read_sql(sql, conn)


# --------------------------------------------------------------------------
# Comparison logic
# --------------------------------------------------------------------------

def _values_equal(a, b) -> bool:
    a_na = pd.isna(a)
    b_na = pd.isna(b)
    if a_na and b_na:
        return True
    if a_na != b_na:
        return False
    return a == b


def _row_key(row: pd.Series, cols: list[str]) -> tuple:
    values = []
    for c in cols:
        v = row[c]
        if pd.isna(v):
            values.append(None)
        elif hasattr(v, "item"):
            values.append(v.item())  # normalize numpy scalars for stable hash/eq
        else:
            values.append(v)
    return tuple(values)


def _counter_to_df(counter: Counter, cols: list[str]) -> pd.DataFrame:
    records = []
    for key, count in counter.items():
        rec = dict(zip(cols, key))
        rec["_occurrences"] = count
        records.append(rec)
    return pd.DataFrame(records, columns=list(cols) + ["_occurrences"])


def compare_dataframes(df_prod: pd.DataFrame, df_ppe: pd.DataFrame, key_columns: list[str] | None = None) -> dict:
    """Dispatch to keyed or multiset comparison depending on whether key
    columns were supplied for this query."""
    if key_columns:
        return _compare_keyed(df_prod, df_ppe, key_columns)
    return _compare_multiset(df_prod, df_ppe)


def _compare_multiset(df_prod: pd.DataFrame, df_ppe: pd.DataFrame) -> dict:
    """No key available: compare full rows as an order-independent multiset.
    A changed value in a row surfaces as one row only-in-Prod + one row
    only-in-PPE, since there's no key to pair them up precisely."""
    prod_cols = list(df_prod.columns)
    ppe_cols = list(df_ppe.columns)
    common_cols = [c for c in prod_cols if c in ppe_cols]

    result = {
        "mode": "multiset",
        "schema_match": prod_cols == ppe_cols,
        "prod_only_columns": [c for c in prod_cols if c not in ppe_cols],
        "ppe_only_columns": [c for c in ppe_cols if c not in prod_cols],
        "prod_row_count": len(df_prod),
        "ppe_row_count": len(df_ppe),
    }

    prod_counter = Counter(_row_key(df_prod.iloc[i], common_cols) for i in range(len(df_prod)))
    ppe_counter = Counter(_row_key(df_ppe.iloc[i], common_cols) for i in range(len(df_ppe)))

    only_prod_counter = prod_counter - ppe_counter  # Counter subtraction: keeps only positive remainders
    only_ppe_counter = ppe_counter - prod_counter
    matched_count = sum((prod_counter & ppe_counter).values())  # intersection = min counts per row value

    result["matched_row_count"] = matched_count
    result["rows_only_in_prod"] = _counter_to_df(only_prod_counter, common_cols)
    result["rows_only_in_ppe"] = _counter_to_df(only_ppe_counter, common_cols)
    result["diff_count"] = (
        int(result["rows_only_in_prod"]["_occurrences"].sum() if not result["rows_only_in_prod"].empty else 0)
        + int(result["rows_only_in_ppe"]["_occurrences"].sum() if not result["rows_only_in_ppe"].empty else 0)
    )

    is_match = result["schema_match"] and result["diff_count"] == 0
    result["status"] = "MATCH" if is_match else "MISMATCH"
    return result


def _compare_keyed(df_prod: pd.DataFrame, df_ppe: pd.DataFrame, key_columns: list[str]) -> dict:
    """Key column(s) known: match rows by key and report precise
    column-level changes for keys present on both sides, plus rows whose
    key exists on only one side. If a key repeats within a side (not
    actually unique), those rows are compared as a mini multiset instead."""
    prod_cols = list(df_prod.columns)
    ppe_cols = list(df_ppe.columns)
    common_cols = [c for c in prod_cols if c in ppe_cols]

    missing_key_cols = [k for k in key_columns if k not in common_cols]
    if missing_key_cols:
        raise ValueError(
            f"Key column(s) {missing_key_cols} not found in both result sets. "
            f"Common columns are: {common_cols}"
        )

    non_key_cols = [c for c in common_cols if c not in key_columns]

    result = {
        "mode": "keyed",
        "key_columns": list(key_columns),
        "schema_match": prod_cols == ppe_cols,
        "prod_only_columns": [c for c in prod_cols if c not in ppe_cols],
        "ppe_only_columns": [c for c in ppe_cols if c not in prod_cols],
        "prod_row_count": len(df_prod),
        "ppe_row_count": len(df_ppe),
    }

    def group(df):
        groups: dict[tuple, list[int]] = {}
        for i in range(len(df)):
            k = _row_key(df.iloc[i], key_columns)
            groups.setdefault(k, []).append(i)
        return groups

    prod_groups = group(df_prod)
    ppe_groups = group(df_ppe)
    prod_keys = set(prod_groups)
    ppe_keys = set(ppe_groups)
    common_keys = prod_keys & ppe_keys
    only_prod_keys = prod_keys - ppe_keys
    only_ppe_keys = ppe_keys - prod_keys

    missing_in_ppe_idx = [i for k in only_prod_keys for i in prod_groups[k]]
    missing_in_prod_idx = [i for k in only_ppe_keys for i in ppe_groups[k]]
    result["missing_in_ppe"] = (
        df_prod.iloc[missing_in_ppe_idx][common_cols].reset_index(drop=True)
        if missing_in_ppe_idx else pd.DataFrame(columns=common_cols)
    )
    result["missing_in_prod"] = (
        df_ppe.iloc[missing_in_prod_idx][common_cols].reset_index(drop=True)
        if missing_in_prod_idx else pd.DataFrame(columns=common_cols)
    )

    column_mismatches = []
    duplicate_keys = []
    dup_only_prod = []
    dup_only_ppe = []

    for k in common_keys:
        p_idxs = prod_groups[k]
        e_idxs = ppe_groups[k]
        if len(p_idxs) == 1 and len(e_idxs) == 1:
            row_p = df_prod.iloc[p_idxs[0]]
            row_e = df_ppe.iloc[e_idxs[0]]
            for col in non_key_cols:
                if not _values_equal(row_p[col], row_e[col]):
                    rec = dict(zip(key_columns, k))
                    rec["column"] = col
                    rec["prod_value"] = row_p[col]
                    rec["ppe_value"] = row_e[col]
                    column_mismatches.append(rec)
        else:
            # Key isn't actually unique on one or both sides -- fall back to
            # a mini multiset comparison of the non-key columns within this
            # key's rows.
            duplicate_keys.append({**dict(zip(key_columns, k)), "prod_count": len(p_idxs), "ppe_count": len(e_idxs)})
            p_counter = Counter(_row_key(df_prod.iloc[i], non_key_cols) for i in p_idxs)
            e_counter = Counter(_row_key(df_ppe.iloc[i], non_key_cols) for i in e_idxs)
            for valtuple, cnt in (p_counter - e_counter).items():
                rec = dict(zip(key_columns, k))
                rec.update(dict(zip(non_key_cols, valtuple)))
                rec["_occurrences"] = cnt
                dup_only_prod.append(rec)
            for valtuple, cnt in (e_counter - p_counter).items():
                rec = dict(zip(key_columns, k))
                rec.update(dict(zip(non_key_cols, valtuple)))
                rec["_occurrences"] = cnt
                dup_only_ppe.append(rec)

    result["column_mismatches"] = pd.DataFrame(
        column_mismatches, columns=list(key_columns) + ["column", "prod_value", "ppe_value"]
    )
    result["duplicate_keys"] = pd.DataFrame(
        duplicate_keys, columns=list(key_columns) + ["prod_count", "ppe_count"]
    )
    result["duplicate_row_diffs_prod"] = pd.DataFrame(
        dup_only_prod, columns=list(key_columns) + non_key_cols + ["_occurrences"]
    )
    result["duplicate_row_diffs_ppe"] = pd.DataFrame(
        dup_only_ppe, columns=list(key_columns) + non_key_cols + ["_occurrences"]
    )

    result["diff_count"] = (
        len(result["missing_in_ppe"])
        + len(result["missing_in_prod"])
        + len(result["column_mismatches"])
        + (int(result["duplicate_row_diffs_prod"]["_occurrences"].sum()) if not result["duplicate_row_diffs_prod"].empty else 0)
        + (int(result["duplicate_row_diffs_ppe"]["_occurrences"].sum()) if not result["duplicate_row_diffs_ppe"].empty else 0)
    )

    is_match = result["schema_match"] and result["diff_count"] == 0
    result["status"] = "MATCH" if is_match else "MISMATCH"
    return result


# --------------------------------------------------------------------------
# Key configuration (keys file + CLI override)
# --------------------------------------------------------------------------

def load_keys_config(path: Path) -> dict[str, list[str]]:
    """Load a JSON file mapping query name (the .sql filename without
    extension) to key column(s). Values may be a list or a comma-separated
    string, e.g. {"daily_totals": ["OrderDate", "Region"], "customers": "CustomerId"}."""
    raw = json.loads(path.read_text())
    normalized: dict[str, list[str]] = {}
    for name, cols in raw.items():
        if isinstance(cols, str):
            cols = [c.strip() for c in cols.split(",") if c.strip()]
        normalized[name] = [str(c).strip() for c in cols]
    return normalized


def parse_key_arg(values: list[str] | None) -> list[str] | None:
    """Flatten --key values (each may itself be comma-separated) into a
    single list of column names."""
    if not values:
        return None
    cols: list[str] = []
    for v in values:
        cols.extend(c.strip() for c in v.split(",") if c.strip())
    return cols or None


# --------------------------------------------------------------------------
# Query discovery / execution
# --------------------------------------------------------------------------

def discover_query_files(queries_dir: Path, single_file: str | None) -> list[Path]:
    if single_file:
        p = Path(single_file)
        if not p.is_absolute() and not p.exists():
            p = queries_dir / single_file
        if not p.exists():
            raise FileNotFoundError(f"SQL file not found: {single_file}")
        return [p]

    if not queries_dir.exists():
        raise FileNotFoundError(f"Queries directory not found: {queries_dir}")
    return sorted(queries_dir.glob("*.sql"))


def process_query_file(path: Path, prod_conn_str: str, ppe_conn_str: str, key_columns: list[str] | None = None) -> dict:
    name = path.stem
    sql_text = path.read_text()
    entry = {"name": name, "file": str(path), "sql": sql_text, "key_columns": key_columns}

    try:
        df_prod = run_query(prod_conn_str, sql_text)
    except Exception as e:
        entry["status"] = "ERROR"
        entry["error"] = f"Prod query failed: {e}"
        return entry

    try:
        df_ppe = run_query(ppe_conn_str, sql_text)
    except Exception as e:
        entry["status"] = "ERROR"
        entry["error"] = f"PPE query failed: {e}"
        return entry

    try:
        comparison = compare_dataframes(df_prod, df_ppe, key_columns)
    except ValueError as e:
        entry["status"] = "ERROR"
        entry["error"] = str(e)
        return entry

    entry.update(comparison)
    return entry


# --------------------------------------------------------------------------
# Report generation
# --------------------------------------------------------------------------

def generate_excel_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils.dataframe import dataframe_to_rows

    wb = Workbook()
    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    mismatch_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    match_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    error_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")

    # --- Summary sheet ---
    summary_ws = wb.active
    summary_ws.title = "Summary"
    summary_headers = ["Query", "Status", "Mode", "Key Columns", f"{prod_label} Rows", f"{ppe_label} Rows",
                        "Differences", "Error"]
    summary_ws.append(summary_headers)
    for cell in summary_ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    for r in results:
        if r.get("status") == "ERROR":
            summary_ws.append([r["name"], "ERROR", "", "", "", "", "", r.get("error", "")])
            fill = error_fill
        else:
            summary_ws.append([
                r["name"], r["status"], r["mode"], ", ".join(r.get("key_columns") or []) or "(none)",
                r["prod_row_count"], r["ppe_row_count"], r["diff_count"], "",
            ])
            fill = match_fill if r["status"] == "MATCH" else mismatch_fill
        for cell in summary_ws[summary_ws.max_row]:
            cell.fill = fill
    for col_cells in summary_ws.columns:
        length = max(len(str(c.value)) for c in col_cells if c.value is not None)
        summary_ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 10), 60)

    def write_table(ws, title, df):
        ws.append([title])
        if df.empty:
            ws.append(["(none)"])
            return
        for row in dataframe_to_rows(df, index=False, header=True):
            ws.append(row)
        header_row_idx = ws.max_row - len(df)
        for cell in ws[header_row_idx]:
            cell.fill = header_fill
            cell.font = header_font

    # --- Per-query sheets ---
    for r in results:
        sheet_name = r["name"][:31] or "query"
        base_name, i = sheet_name, 1
        while sheet_name in wb.sheetnames:  # openpyxl requires unique sheet names
            suffix = f"_{i}"
            sheet_name = base_name[: 31 - len(suffix)] + suffix
            i += 1
        ws = wb.create_sheet(sheet_name)

        if r.get("status") == "ERROR":
            ws.append(["ERROR"])
            ws.append([r.get("error", "")])
            continue

        ws.append([f"{prod_label} rows: {r['prod_row_count']}   {ppe_label} rows: {r['ppe_row_count']}   "
                   f"Mode: {r['mode']}   Status: {r['status']}"])
        ws.append([])

        if not r["schema_match"]:
            ws.append(["Schema mismatch"])
            ws.append([f"{prod_label}-only columns", ", ".join(r["prod_only_columns"]) or "(none)"])
            ws.append([f"{ppe_label}-only columns", ", ".join(r["ppe_only_columns"]) or "(none)"])
            ws.append([])

        if r["mode"] == "keyed":
            write_table(ws, f"Rows with keys only in {prod_label} (missing from {ppe_label})", r["missing_in_ppe"])
            ws.append([])
            write_table(ws, f"Rows with keys only in {ppe_label} (missing from {prod_label})", r["missing_in_prod"])
            ws.append([])
            write_table(ws, "Column-level mismatches for matching keys", r["column_mismatches"])
            if not r["duplicate_keys"].empty:
                ws.append([])
                write_table(ws, "Keys that are not unique (row counts per side)", r["duplicate_keys"])
                ws.append([])
                write_table(ws, f"Within duplicate keys: rows only in {prod_label}", r["duplicate_row_diffs_prod"])
                ws.append([])
                write_table(ws, f"Within duplicate keys: rows only in {ppe_label}", r["duplicate_row_diffs_ppe"])
        else:
            write_table(ws, f"Rows only in {prod_label} (\"_occurrences\" = how many times this exact row appears)",
                        r["rows_only_in_prod"])
            ws.append([])
            write_table(ws, f"Rows only in {ppe_label} (\"_occurrences\" = how many times this exact row appears)",
                        r["rows_only_in_ppe"])

    wb.save(output_path)


def generate_html_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str):
    css = """
    <style>
        body { font-family: -apple-system, Segoe UI, Arial, sans-serif; margin: 24px; color: #1a1a1a; }
        h1 { font-size: 20px; }
        h2 { font-size: 16px; margin-top: 36px; border-bottom: 2px solid #305496; padding-bottom: 4px; }
        h3 { font-size: 14px; margin-top: 20px; }
        table { border-collapse: collapse; margin: 8px 0 16px 0; width: 100%; font-size: 13px; }
        th, td { border: 1px solid #ccc; padding: 4px 8px; text-align: left; }
        th { background: #305496; color: white; }
        tr:nth-child(even) { background: #f7f7f7; }
        .status-MATCH { color: #1a7a1a; font-weight: bold; }
        .status-MISMATCH { color: #b30000; font-weight: bold; }
        .status-ERROR { color: #b36b00; font-weight: bold; }
        .meta { color: #555; font-size: 13px; }
        .summary-table td, .summary-table th { text-align: center; }
        .summary-table td:first-child, .summary-table th:first-child { text-align: left; }
    </style>
    """

    html_parts = [
        "<html><head><meta charset='utf-8'>", css, "</head><body>",
        f"<h1>SQL Server {prod_label} vs {ppe_label} Comparison Report</h1>",
        f"<p class='meta'>Generated: {dt.datetime.now().isoformat(timespec='seconds')}</p>",
        "<h2>Summary</h2>",
        "<table class='summary-table'><tr><th>Query</th><th>Status</th><th>Mode</th><th>Key Columns</th>"
        f"<th>{prod_label} Rows</th><th>{ppe_label} Rows</th><th>Differences</th><th>Error</th></tr>",
    ]
    for r in results:
        if r.get("status") == "ERROR":
            html_parts.append(
                f"<tr><td>{r['name']}</td><td class='status-ERROR'>ERROR</td>"
                f"<td colspan='5'></td><td>{r.get('error','')}</td></tr>"
            )
        else:
            html_parts.append(
                f"<tr><td>{r['name']}</td><td class='status-{r['status']}'>{r['status']}</td>"
                f"<td>{r['mode']}</td><td>{', '.join(r.get('key_columns') or []) or '(none)'}</td>"
                f"<td>{r['prod_row_count']}</td><td>{r['ppe_row_count']}</td>"
                f"<td>{r['diff_count']}</td><td></td></tr>"
            )
    html_parts.append("</table>")

    def add_table(title, df, note=""):
        html_parts.append(f"<h3>{title}</h3>" + (f"<p class='meta'>{note}</p>" if note else ""))
        if df.empty:
            html_parts.append("<p>(none)</p>")
        else:
            html_parts.append(df.to_html(index=False, escape=True))

    for r in results:
        html_parts.append(f"<h2>{r['name']}</h2>")
        if r.get("status") == "ERROR":
            html_parts.append(f"<p class='status-ERROR'>ERROR: {r.get('error','')}</p>")
            continue

        html_parts.append(
            f"<p class='meta'>{prod_label} rows: {r['prod_row_count']} &nbsp;|&nbsp; "
            f"{ppe_label} rows: {r['ppe_row_count']} &nbsp;|&nbsp; "
            f"Mode: {r['mode']} &nbsp;|&nbsp; "
            f"Status: <span class='status-{r['status']}'>{r['status']}</span></p>"
        )

        if not r["schema_match"]:
            html_parts.append(
                f"<p><strong>Schema mismatch.</strong> "
                f"{prod_label}-only columns: {', '.join(r['prod_only_columns']) or '(none)'} &nbsp;|&nbsp; "
                f"{ppe_label}-only columns: {', '.join(r['ppe_only_columns']) or '(none)'}</p>"
            )

        if r["mode"] == "keyed":
            add_table(f"Rows with keys only in {prod_label} (missing from {ppe_label})", r["missing_in_ppe"])
            add_table(f"Rows with keys only in {ppe_label} (missing from {prod_label})", r["missing_in_prod"])
            add_table("Column-level mismatches for matching keys", r["column_mismatches"])
            if not r["duplicate_keys"].empty:
                add_table("Keys that are not unique (row counts per side)", r["duplicate_keys"])
                add_table(f"Within duplicate keys: rows only in {prod_label}", r["duplicate_row_diffs_prod"])
                add_table(f"Within duplicate keys: rows only in {ppe_label}", r["duplicate_row_diffs_ppe"])
        else:
            add_table(f"Rows only in {prod_label}", r["rows_only_in_prod"],
                      note="_occurrences = how many times this exact row appears")
            add_table(f"Rows only in {ppe_label}", r["rows_only_in_ppe"],
                      note="_occurrences = how many times this exact row appears")

    html_parts.append("</body></html>")
    output_path.write_text("\n".join(html_parts))


# --------------------------------------------------------------------------
# Main
# --------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Compare SQL query results between Prod and PPE SQL Server.")
    parser.add_argument("--config", default="config.json", help="Path to connection config JSON (default: config.json)")
    parser.add_argument("--queries-dir", default="queries", help="Directory of .sql files to run (default: queries)")
    parser.add_argument("--file", default=None, help="Run only this single .sql file instead of the whole directory")
    parser.add_argument("--output-dir", default="reports", help="Directory to write reports to (default: reports)")
    parser.add_argument("--format", choices=["excel", "html", "both"], default="both", help="Report format(s) to generate")
    parser.add_argument("--keys-file", default=None,
                         help="Path to a JSON file mapping query name -> key column(s) for keyed comparison "
                              "(default: keys.json if it exists; see keys.example.json)")
    parser.add_argument("--key", action="append", default=None,
                         help="Key column name(s) for keyed comparison, e.g. --key CustomerId or "
                              "--key CustomerId,Region. May be repeated. Only valid together with --file; "
                              "overrides any entry for this query in --keys-file. Use to test a key without "
                              "editing the keys file.")
    args = parser.parse_args()

    if args.key and not args.file:
        parser.error("--key requires --file (a key applies to one query); "
                     "use --keys-file to set keys for multiple queries at once.")

    config_path = Path(args.config)
    if not config_path.exists():
        print(f"Config file not found: {config_path}", file=sys.stderr)
        sys.exit(1)
    config = json.loads(config_path.read_text())

    driver = config.get("driver", "ODBC Driver 18 for SQL Server")
    prod_label = config.get("prod", {}).get("label", "Prod")
    ppe_label = config.get("ppe", {}).get("label", "PPE")
    prod_conn_str = build_connection_string(config["prod"], driver)
    ppe_conn_str = build_connection_string(config["ppe"], driver)

    if args.keys_file:
        keys_file_path = Path(args.keys_file)
        if not keys_file_path.exists():
            print(f"Keys file not found: {keys_file_path}", file=sys.stderr)
            sys.exit(1)
        keys_config = load_keys_config(keys_file_path)
    else:
        default_keys_file = Path("keys.json")
        keys_config = load_keys_config(default_keys_file) if default_keys_file.exists() else {}

    cli_key_columns = parse_key_arg(args.key)

    queries_dir = Path(args.queries_dir)
    query_files = discover_query_files(queries_dir, args.file)
    if not query_files:
        print(f"No .sql files found in {queries_dir}", file=sys.stderr)
        sys.exit(1)

    print(f"Running {len(query_files)} quer{'y' if len(query_files)==1 else 'ies'} against {prod_label} and {ppe_label}...")

    results = []
    for path in query_files:
        key_columns = cli_key_columns if (args.file and cli_key_columns) else keys_config.get(path.stem)
        label = f" (key: {', '.join(key_columns)})" if key_columns else ""
        print(f"  - {path.name}{label}")
        try:
            entry = process_query_file(path, prod_conn_str, ppe_conn_str, key_columns)
        except Exception:
            entry = {"name": path.stem, "file": str(path), "status": "ERROR", "error": traceback.format_exc()}
        results.append(entry)
        print(f"    -> {entry.get('status')}")

    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")

    if args.format in ("excel", "both"):
        xlsx_path = output_dir / f"comparison_report_{timestamp}.xlsx"
        generate_excel_report(results, xlsx_path, prod_label, ppe_label)
        print(f"Excel report: {xlsx_path}")

    if args.format in ("html", "both"):
        html_path = output_dir / f"comparison_report_{timestamp}.html"
        generate_html_report(results, html_path, prod_label, ppe_label)
        print(f"HTML report: {html_path}")

    mismatches = [r for r in results if r.get("status") == "MISMATCH"]
    errors = [r for r in results if r.get("status") == "ERROR"]
    if errors or mismatches:
        sys.exit(2)


if __name__ == "__main__":
    main()
