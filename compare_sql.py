#!/usr/bin/env python3
"""
compare_sql.py

Connects to a Prod and a PPE SQL Server instance (Windows/Integrated auth,
Encrypt + TrustServerCertificate enabled), runs one or more .sql query files
against both, and compares the results, writing an Excel + HTML diff report.

Differences are reported using PPE as the "changed" side relative to Prod:

  * Added   -- present in PPE, not in Prod (new in PPE)
  * Deleted -- present in Prod, not in PPE (removed from PPE)
  * Updated -- same key present on both sides, but one or more column values
               differ (only available in keyed mode -- see below)

Both reports show only a one-line summary per query at first; click a query
(HTML) or use the row-group +/- (Excel) to expand its Added/Updated/Deleted
detail underneath.

Two comparison modes, chosen per query:

  * Keyed (precise column-level diff) -- used when key column(s) are known
    for a query, either from a --keys-file JSON mapping or a --key CLI
    argument. Updated rows are shown as a single table with every column;
    changed cells show the old value struck through next to the new value.

  * Multiset (order/key-independent, the default) -- used when no key is
    known for a query. Full rows are compared as a bag: a row matches if the
    same combination of values appears the same number of times on both
    sides, regardless of order. There's no "Updated" in this mode -- a
    changed value in a row shows up as one Deleted row + one Added row,
    since there's no key to say the two rows are "the same" record.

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
import html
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


def _fmt_value(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
        return "NULL"
    return str(v)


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


def _with_occurrences(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    if df.empty:
        return pd.DataFrame(columns=list(cols) + ["_occurrences"])
    df = df.copy()
    df["_occurrences"] = 1
    return df


def compare_dataframes(df_prod: pd.DataFrame, df_ppe: pd.DataFrame, key_columns: list[str] | None = None) -> dict:
    """Dispatch to keyed or multiset comparison depending on whether key
    columns were supplied for this query."""
    if key_columns:
        return _compare_keyed(df_prod, df_ppe, key_columns)
    return _compare_multiset(df_prod, df_ppe)


def _compare_multiset(df_prod: pd.DataFrame, df_ppe: pd.DataFrame) -> dict:
    """No key available: compare full rows as an order-independent multiset.
    A changed value in a row surfaces as one Deleted row + one Added row,
    since there's no key to pair them up precisely."""
    prod_cols = list(df_prod.columns)
    ppe_cols = list(df_ppe.columns)
    common_cols = [c for c in prod_cols if c in ppe_cols]

    result = {
        "mode": "multiset",
        "key_columns": None,
        "schema_match": prod_cols == ppe_cols,
        "prod_only_columns": [c for c in prod_cols if c not in ppe_cols],
        "ppe_only_columns": [c for c in ppe_cols if c not in prod_cols],
        "prod_row_count": len(df_prod),
        "ppe_row_count": len(df_ppe),
    }

    prod_counter = Counter(_row_key(df_prod.iloc[i], common_cols) for i in range(len(df_prod)))
    ppe_counter = Counter(_row_key(df_ppe.iloc[i], common_cols) for i in range(len(df_ppe)))

    deleted_counter = prod_counter - ppe_counter  # in Prod, not in PPE -> deleted from PPE
    added_counter = ppe_counter - prod_counter    # in PPE, not in Prod -> added to PPE
    matched_count = sum((prod_counter & ppe_counter).values())

    result["matched_row_count"] = matched_count
    result["deleted_rows"] = _counter_to_df(deleted_counter, common_cols)
    result["added_rows"] = _counter_to_df(added_counter, common_cols)
    result["updated_rows"] = []
    result["duplicate_keys"] = pd.DataFrame()

    result["added_count"] = int(result["added_rows"]["_occurrences"].sum()) if not result["added_rows"].empty else 0
    result["deleted_count"] = int(result["deleted_rows"]["_occurrences"].sum()) if not result["deleted_rows"].empty else 0
    result["updated_count"] = 0
    result["diff_count"] = result["added_count"] + result["deleted_count"] + result["updated_count"]

    result["status"] = "MATCH" if (result["schema_match"] and result["diff_count"] == 0) else "MISMATCH"
    return result


def _compare_keyed(df_prod: pd.DataFrame, df_ppe: pd.DataFrame, key_columns: list[str]) -> dict:
    """Key column(s) known: match rows by key. Keys present on only one side
    become Added/Deleted rows; keys present on both sides with a differing
    column become an Updated row. If a key repeats within a side (not
    actually unique), those rows are compared as a mini multiset instead and
    folded into Added/Deleted, with a separate warning table."""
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
    display_cols = list(key_columns) + non_key_cols

    result = {
        "mode": "keyed",
        "key_columns": list(key_columns),
        "non_key_columns": non_key_cols,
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
    only_prod_keys = prod_keys - ppe_keys  # deleted: key only in Prod
    only_ppe_keys = ppe_keys - prod_keys   # added: key only in PPE

    deleted_idx = [i for k in only_prod_keys for i in prod_groups[k]]
    added_idx = [i for k in only_ppe_keys for i in ppe_groups[k]]
    deleted_df = (df_prod.iloc[deleted_idx][common_cols].reset_index(drop=True)
                  if deleted_idx else pd.DataFrame(columns=common_cols))
    added_df = (df_ppe.iloc[added_idx][common_cols].reset_index(drop=True)
                if added_idx else pd.DataFrame(columns=common_cols))
    deleted_df = _with_occurrences(deleted_df, common_cols)
    added_df = _with_occurrences(added_df, common_cols)

    updated_rows = []
    duplicate_keys = []
    dup_deleted_records = []
    dup_added_records = []

    for k in common_keys:
        p_idxs = prod_groups[k]
        e_idxs = ppe_groups[k]
        if len(p_idxs) == 1 and len(e_idxs) == 1:
            row_p = df_prod.iloc[p_idxs[0]]
            row_e = df_ppe.iloc[e_idxs[0]]
            changed_cols = [c for c in non_key_cols if not _values_equal(row_p[c], row_e[c])]
            if changed_cols:
                rec = {}
                for c in key_columns:
                    rec[c] = {"prod": row_p[c], "ppe": row_e[c], "changed": False}
                for c in non_key_cols:
                    rec[c] = {"prod": row_p[c], "ppe": row_e[c], "changed": c in changed_cols}
                updated_rows.append(rec)
        else:
            # Key isn't actually unique on one or both sides -- fall back to
            # a mini multiset comparison of the non-key columns within this
            # key's rows, folded into Added/Deleted.
            duplicate_keys.append({**dict(zip(key_columns, k)), "prod_count": len(p_idxs), "ppe_count": len(e_idxs)})
            p_counter = Counter(_row_key(df_prod.iloc[i], non_key_cols) for i in p_idxs)
            e_counter = Counter(_row_key(df_ppe.iloc[i], non_key_cols) for i in e_idxs)
            for valtuple, cnt in (p_counter - e_counter).items():
                rec = dict(zip(key_columns, k))
                rec.update(dict(zip(non_key_cols, valtuple)))
                rec["_occurrences"] = cnt
                dup_deleted_records.append(rec)
            for valtuple, cnt in (e_counter - p_counter).items():
                rec = dict(zip(key_columns, k))
                rec.update(dict(zip(non_key_cols, valtuple)))
                rec["_occurrences"] = cnt
                dup_added_records.append(rec)

    dup_deleted_df = pd.DataFrame(dup_deleted_records, columns=common_cols + ["_occurrences"])
    dup_added_df = pd.DataFrame(dup_added_records, columns=common_cols + ["_occurrences"])

    deleted_df = pd.concat([deleted_df, dup_deleted_df], ignore_index=True) if not dup_deleted_df.empty else deleted_df
    added_df = pd.concat([added_df, dup_added_df], ignore_index=True) if not dup_added_df.empty else added_df

    # Reorder so key columns lead, for readability.
    result["deleted_rows"] = deleted_df[display_cols + ["_occurrences"]] if not deleted_df.empty else deleted_df
    result["added_rows"] = added_df[display_cols + ["_occurrences"]] if not added_df.empty else added_df
    result["updated_rows"] = updated_rows
    result["duplicate_keys"] = pd.DataFrame(duplicate_keys, columns=list(key_columns) + ["prod_count", "ppe_count"])

    result["added_count"] = int(result["added_rows"]["_occurrences"].sum()) if not result["added_rows"].empty else 0
    result["deleted_count"] = int(result["deleted_rows"]["_occurrences"].sum()) if not result["deleted_rows"].empty else 0
    result["updated_count"] = len(updated_rows)
    result["diff_count"] = result["added_count"] + result["deleted_count"] + result["updated_count"]

    result["status"] = "MATCH" if (result["schema_match"] and result["diff_count"] == 0) else "MISMATCH"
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
# Excel report -- one sheet, per-query rows collapsed into a native Excel
# row group (outline). Only the summary row per query is visible until the
# +/- in the row-header gutter is clicked to expand it.
# --------------------------------------------------------------------------

def generate_excel_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str):
    from openpyxl import Workbook
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils.dataframe import dataframe_to_rows

    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    mismatch_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    match_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    error_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    changed_cell_fill = PatternFill(start_color="FFF6D8", end_color="FFF6D8", fill_type="solid")
    old_font = InlineFont(strike=True, color="B30000")
    new_font = InlineFont(b=True, color="1A7A1A")

    def diff_rich_text(prod_val, ppe_val):
        return CellRichText(
            TextBlock(old_font, _fmt_value(prod_val)),
            "  →  ",
            TextBlock(new_font, _fmt_value(ppe_val)),
        )

    wb = Workbook()
    ws = wb.active
    ws.title = "Report"
    ws.sheet_properties.outlinePr.summaryBelow = False  # group header sits ABOVE its (collapsible) detail rows
    ws.sheet_view.showOutlineSymbols = True

    def set_outline(row_idx, level, hidden=True):
        rd = ws.row_dimensions[row_idx]
        rd.outline_level = level
        rd.hidden = hidden

    ws.append([f"SQL Server {prod_label} vs {ppe_label} Comparison Report"])
    ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=14)
    ws.append([f"Generated: {dt.datetime.now().isoformat(timespec='seconds')}   |   "
               f"Added = in {ppe_label}, not {prod_label}.  Updated = value changed (struck-through old → new).  "
               f"Deleted = in {prod_label}, not {ppe_label}.   Click the +/- in the row gutter to expand a query."])
    ws.append([])

    summary_headers = ["Query", "Status", "Mode", "Key Columns", f"{prod_label} Rows", f"{ppe_label} Rows",
                        "Added", "Updated", "Deleted", "Differences", "Error"]
    ws.append(summary_headers)
    for cell in ws[ws.max_row]:
        cell.fill = header_fill
        cell.font = header_font

    def write_plain_table(df, level):
        if df is None or df.empty:
            ws.append(["(none)"])
            set_outline(ws.max_row, level)
            return
        for i, row in enumerate(dataframe_to_rows(df, index=False, header=True)):
            ws.append(row)
            r = ws.max_row
            set_outline(r, level)
            if i == 0:
                for cell in ws[r]:
                    cell.fill = header_fill
                    cell.font = header_font

    def write_updated_table(updated_rows, key_columns, non_key_cols, level):
        if not updated_rows:
            ws.append(["(none)"])
            set_outline(ws.max_row, level)
            return
        display_cols = list(key_columns) + list(non_key_cols)
        ws.append(display_cols)
        r = ws.max_row
        set_outline(r, level)
        for cell in ws[r]:
            cell.fill = header_fill
            cell.font = header_font
        for rec in updated_rows:
            ws.append([None] * len(display_cols))
            r = ws.max_row
            set_outline(r, level)
            for ci, col in enumerate(display_cols, start=1):
                info = rec[col]
                c = ws.cell(row=r, column=ci)
                if info["changed"]:
                    c.value = diff_rich_text(info["prod"], info["ppe"])
                    c.fill = changed_cell_fill
                else:
                    c.value = _fmt_value(info["prod"])

    def write_subsection_title(text, level):
        ws.append([text])
        set_outline(ws.max_row, level)
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True)

    for r in results:
        if r.get("status") == "ERROR":
            ws.append([r["name"], "ERROR", "", "", "", "", "", "", "", "", r.get("error", "")])
            fill = error_fill
            for cell in ws[ws.max_row]:
                cell.fill = fill
            ws.append([])
            continue

        ws.append([
            r["name"], r["status"], r["mode"], ", ".join(r.get("key_columns") or []) or "(none)",
            r["prod_row_count"], r["ppe_row_count"], r["added_count"], r["updated_count"], r["deleted_count"],
            r["diff_count"], "",
        ])
        fill = match_fill if r["status"] == "MATCH" else mismatch_fill
        for cell in ws[ws.max_row]:
            cell.fill = fill

        if not r["schema_match"]:
            write_subsection_title(
                f"Schema mismatch -- {prod_label}-only columns: {', '.join(r['prod_only_columns']) or '(none)'}; "
                f"{ppe_label}-only columns: {', '.join(r['ppe_only_columns']) or '(none)'}", 1)

        write_subsection_title(f"Added ({r['added_count']}) -- in {ppe_label}, not in {prod_label}", 1)
        write_plain_table(r["added_rows"], 2)

        write_subsection_title(f"Updated ({r['updated_count']})"
                                + ("" if r["mode"] == "keyed" else " -- N/A (no key; changes appear as Added+Deleted pairs)"),
                                1)
        if r["mode"] == "keyed":
            write_updated_table(r["updated_rows"], r["key_columns"], r["non_key_columns"], 2)
        else:
            ws.append(["(none)"])
            set_outline(ws.max_row, 2)

        write_subsection_title(f"Deleted ({r['deleted_count']}) -- in {prod_label}, not in {ppe_label}", 1)
        write_plain_table(r["deleted_rows"], 2)

        if r["mode"] == "keyed" and not r["duplicate_keys"].empty:
            write_subsection_title("Non-unique keys (row counts per side; extra rows folded into Added/Deleted above)", 1)
            write_plain_table(r["duplicate_keys"], 2)

        ws.append([])

    def cell_len(value) -> int:
        if value is None:
            return 0
        try:
            return sum(len(str(getattr(part, "text", part))) for part in value)
        except TypeError:
            return len(str(value))

    for col_cells in ws.columns:
        length = max((cell_len(c.value) for c in col_cells), default=0)
        ws.column_dimensions[col_cells[0].column_letter].width = min(max(length + 2, 10), 60)

    wb.save(output_path)


# --------------------------------------------------------------------------
# HTML report -- summary table only, visible on load. Clicking a query row
# toggles its detail block below; Added/Updated/Deleted inside each block
# are native <details> disclosure widgets.
# --------------------------------------------------------------------------

def _html_fmt(v) -> str:
    if v is None or (isinstance(v, float) and pd.isna(v)) or pd.isna(v):
        return "<span class='null-val'>NULL</span>"
    return html.escape(str(v))


def _updated_table_html(updated_rows, key_columns, non_key_cols) -> str:
    if not updated_rows:
        return "<p>(none)</p>"
    display_cols = list(key_columns) + list(non_key_cols)
    parts = ["<table><tr>"] + [f"<th>{html.escape(c)}</th>" for c in display_cols] + ["</tr>"]
    for rec in updated_rows:
        parts.append("<tr>")
        for col in display_cols:
            info = rec[col]
            if info["changed"]:
                parts.append(
                    f"<td class='changed-cell'><span class='old-val'>{_html_fmt(info['prod'])}</span>"
                    f"<span class='new-val'>{_html_fmt(info['ppe'])}</span></td>"
                )
            else:
                parts.append(f"<td>{_html_fmt(info['prod'])}</td>")
        parts.append("</tr>")
    parts.append("</table>")
    return "".join(parts)


def generate_html_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str):
    css = """
    <style>
        body { font-family: -apple-system, Segoe UI, Arial, sans-serif; margin: 24px; color: #1a1a1a; }
        h1 { font-size: 20px; }
        h2 { font-size: 16px; margin-top: 8px; }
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
        .summary-row { cursor: pointer; }
        .summary-row:hover { filter: brightness(0.94); }
        .row-MATCH { background: #eaf7ea; }
        .row-MISMATCH { background: #fdeaea; }
        .row-ERROR { background: #fff6df; }
        .detail-block { margin: 4px 0 28px 0; padding: 4px 18px 14px 18px; border: 1px solid #ddd;
                         border-left: 4px solid #305496; border-radius: 4px; background: #fafafa; }
        details { margin: 8px 0; }
        details > summary { cursor: pointer; font-weight: 600; padding: 4px 0; }
        .changed-cell { background: #FFF6D8; }
        .old-val { color: #b30000; text-decoration: line-through; margin-right: 6px; }
        .old-val::after { content: " \\2192 "; text-decoration: none; color: #555; }
        .new-val { color: #1a7a1a; font-weight: 700; }
        .null-val { color: #999; font-style: italic; }
    </style>
    """
    js = """
    <script>
    function toggleDetail(id) {
        var el = document.getElementById(id);
        if (!el) return;
        el.style.display = (el.style.display === 'none' || el.style.display === '') ? 'block' : 'none';
    }
    </script>
    """

    html_parts = [
        "<html><head><meta charset='utf-8'>", css, js, "</head><body>",
        f"<h1>SQL Server {prod_label} vs {ppe_label} Comparison Report</h1>",
        f"<p class='meta'>Generated: {dt.datetime.now().isoformat(timespec='seconds')}<br>"
        f"<strong>Added</strong> = in {ppe_label}, not in {prod_label}. "
        f"<strong>Updated</strong> = value changed (old value struck through → new value). "
        f"<strong>Deleted</strong> = in {prod_label}, not in {ppe_label}. "
        "Click a row below to expand its details.</p>",
        "<table class='summary-table'><tr><th>Query</th><th>Status</th><th>Mode</th><th>Key Columns</th>"
        f"<th>{prod_label} Rows</th><th>{ppe_label} Rows</th><th>Added</th><th>Updated</th><th>Deleted</th><th>Error</th></tr>",
    ]

    for i, r in enumerate(results):
        detail_id = f"detail-{i}"
        if r.get("status") == "ERROR":
            html_parts.append(
                f"<tr class='row-ERROR'><td>{html.escape(r['name'])}</td><td class='status-ERROR'>ERROR</td>"
                f"<td colspan='6'></td><td>{html.escape(r.get('error',''))}</td></tr>"
            )
            continue
        status = r["status"]
        html_parts.append(
            f"<tr class='summary-row row-{status}' onclick=\"toggleDetail('{detail_id}')\">"
            f"<td>{html.escape(r['name'])}</td><td class='status-{status}'>{status}</td>"
            f"<td>{r['mode']}</td><td>{html.escape(', '.join(r.get('key_columns') or []) or '(none)')}</td>"
            f"<td>{r['prod_row_count']}</td><td>{r['ppe_row_count']}</td>"
            f"<td>{r['added_count']}</td><td>{r['updated_count']}</td><td>{r['deleted_count']}</td><td></td></tr>"
        )
    html_parts.append("</table>")

    for i, r in enumerate(results):
        if r.get("status") == "ERROR":
            continue
        detail_id = f"detail-{i}"
        html_parts.append(f"<div id='{detail_id}' class='detail-block' style='display:none'>")
        html_parts.append(f"<h2>{html.escape(r['name'])}</h2>")
        html_parts.append(
            f"<p class='meta'>{prod_label} rows: {r['prod_row_count']} &nbsp;|&nbsp; "
            f"{ppe_label} rows: {r['ppe_row_count']} &nbsp;|&nbsp; Mode: {r['mode']} &nbsp;|&nbsp; "
            f"Status: <span class='status-{r['status']}'>{r['status']}</span></p>"
        )
        if not r["schema_match"]:
            html_parts.append(
                f"<p><strong>Schema mismatch.</strong> "
                f"{prod_label}-only columns: {html.escape(', '.join(r['prod_only_columns']) or '(none)')} &nbsp;|&nbsp; "
                f"{ppe_label}-only columns: {html.escape(', '.join(r['ppe_only_columns']) or '(none)')}</p>"
            )

        html_parts.append(f"<details open><summary>Added ({r['added_count']}) "
                           f"— in {ppe_label}, not in {prod_label}</summary>")
        html_parts.append(r["added_rows"].to_html(index=False, escape=True) if not r["added_rows"].empty else "<p>(none)</p>")
        html_parts.append("</details>")

        if r["mode"] == "keyed":
            html_parts.append(f"<details open><summary>Updated ({r['updated_count']})</summary>")
            html_parts.append(_updated_table_html(r["updated_rows"], r["key_columns"], r["non_key_columns"]))
            html_parts.append("</details>")
        else:
            html_parts.append(
                "<details><summary>Updated — N/A</summary>"
                "<p class='meta'>No key specified for this query, so a changed value can't be distinguished "
                "from an add+delete pair. Add a key (keys.json or --key) for precise Updated diffs.</p></details>"
            )

        html_parts.append(f"<details open><summary>Deleted ({r['deleted_count']}) "
                           f"— in {prod_label}, not in {ppe_label}</summary>")
        html_parts.append(r["deleted_rows"].to_html(index=False, escape=True) if not r["deleted_rows"].empty else "<p>(none)</p>")
        html_parts.append("</details>")

        if r["mode"] == "keyed" and not r["duplicate_keys"].empty:
            html_parts.append("<details><summary>Non-unique keys "
                               f"({len(r['duplicate_keys'])}) — row counts per side; "
                               "extra rows are folded into Added/Deleted above</summary>")
            html_parts.append(r["duplicate_keys"].to_html(index=False, escape=True))
            html_parts.append("</details>")

        html_parts.append("</div>")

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
