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

Optionally, an expectations file (--expectations-file, default
expectations.json) lists the changes a requirement says SHOULD exist per
query -- e.g. "CustomerId 5's Amount changes from 20 to 99". Every Added,
Updated, and Deleted item found is then cross-checked against that list and
tagged Expected (with the requirement's reason) or Unexpected (needs
review), and any expected change that was never observed is called out
separately as a "missing expected change" -- useful for confirming a
deployed change actually took effect. See expectations.example.json.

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

    # Run a query with {{Placeholder}} tokens once per input set (see params.example.json) --
    # each input set is run and reported as its own separate result
    python compare_sql.py --config config.json --params-file params.json
    python compare_sql.py --config config.json --file queries/orders_by_day.sql --param RegionId=1
"""

from __future__ import annotations

import argparse
import datetime as dt
import html
import json
import re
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
            # Column-wise .iat access (not a single-row .iloc Series) so each
            # value keeps its own column's dtype -- a mixed-dtype row read as
            # one Series gets upcast (e.g. an int key becomes 1.0).
            p_idx, e_idx = p_idxs[0], e_idxs[0]
            pv = lambda c: df_prod[c].iat[p_idx]
            ev = lambda c: df_ppe[c].iat[e_idx]
            changed_cols = [c for c in non_key_cols if not _values_equal(pv(c), ev(c))]
            if changed_cols:
                rec = {}
                for c in key_columns:
                    rec[c] = {"prod": pv(c), "ppe": ev(c), "changed": False}
                for c in non_key_cols:
                    rec[c] = {"prod": pv(c), "ppe": ev(c), "changed": c in changed_cols}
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

def load_keys_config(path: Path) -> dict[str, dict]:
    """Load a JSON file mapping query name (the .sql filename without
    extension) to its key column(s), and optionally a mapping from that
    query's columns to a changed-rows table's columns (see
    --changed-rows-file). Each entry can be:
      - a list or comma-separated string of key column(s) (simple form), e.g.
        {"customers": "CustomerId"}
      - an object for keyed comparison plus a changed-rows key mapping:
        {"orders_by_day": {"key": ["OrderId"], "changed_rows_map": {"OrderId": "SourceOrderId"}}}
        "key" may be omitted for a multiset-mode query that still wants its
        Added/Deleted rows cross-checked against the changed-rows table.
    Returns {query_name: {"key": list[str] | None, "changed_rows_map": dict[str, str] | None}}."""
    raw = json.loads(path.read_text(encoding="utf-8"))
    normalized: dict[str, dict] = {}
    for name, value in raw.items():
        if isinstance(value, dict):
            key = value.get("key")
            if isinstance(key, str):
                key = [c.strip() for c in key.split(",") if c.strip()]
            elif key is not None:
                key = [str(c).strip() for c in key]
            normalized[name] = {"key": key, "changed_rows_map": value.get("changed_rows_map")}
        else:
            cols = value
            if isinstance(cols, str):
                cols = [c.strip() for c in cols.split(",") if c.strip()]
            normalized[name] = {"key": [str(c).strip() for c in cols], "changed_rows_map": None}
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


def parse_changed_rows_map_arg(values: list[str] | None) -> dict[str, str] | None:
    """Parse --changed-rows-map values like 'CustomerId=CustomerId,OrderId=SourceOrderId'
    (repeatable, comma-separated) into {local_column: changed_rows_column}."""
    if not values:
        return None
    mapping: dict[str, str] = {}
    for v in values:
        for pair in v.split(","):
            pair = pair.strip()
            if not pair:
                continue
            if "=" not in pair:
                raise ValueError(f"Invalid --changed-rows-map entry '{pair}', expected LocalColumn=ChangedRowsColumn")
            local, remote = pair.split("=", 1)
            mapping[local.strip()] = remote.strip()
    return mapping or None


# --------------------------------------------------------------------------
# Query parameterization: a .sql file with {{Placeholder}} tokens can be run
# once per input set from a params.json file, each producing its own
# separate, separately-reported result -- for queries whose WHERE clause
# needs to be exercised against several different values (region, date
# range, customer tier, ...) in the same run.
# --------------------------------------------------------------------------

_PARAM_TOKEN_RE = re.compile(r"\{\{(\w+)\}\}")


def _sql_literal(value) -> str:
    """Render a Python value as a SQL literal for substitution into a query
    template. Strings are single-quoted with internal quotes doubled; lists/
    tuples become a comma-separated list of literals, for `IN ({{Ids}})`."""
    if value is None:
        return "NULL"
    if isinstance(value, (list, tuple)):
        return ", ".join(_sql_literal(v) for v in value)
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, (int, float)):
        return str(value)
    return "'" + str(value).replace("'", "''") + "'"


def render_query(sql_text: str, params: dict) -> str:
    """Substitute every {{Name}} token in `sql_text` with params["Name"]'s
    SQL-literal form. Raises ValueError naming the missing key if a token in
    the query has no matching entry in `params`."""
    def repl(m: re.Match) -> str:
        name = m.group(1)
        if name not in params:
            raise ValueError(f"Query references {{{{{name}}}}} but no value was provided for it in params.json")
        return _sql_literal(params[name])
    return _PARAM_TOKEN_RE.sub(repl, sql_text)


def _param_label(params: dict) -> str:
    """Short human-readable label for one parameter set, e.g. 'RegionId=5,
    Status=Active' -- used in the report's query name and as part of its
    manual-validation row-id namespace."""
    return ", ".join(f"{k}={_fmt_value(v)}" for k, v in params.items())


def load_params_config(path: Path) -> dict[str, list[dict]]:
    """Load a params.json file mapping query name -> list of parameter sets
    to run that query with, one result per set. A query not listed here (or
    listed with an empty list) runs once, unsubstituted, as before."""
    raw = json.loads(path.read_text(encoding="utf-8"))
    normalized: dict[str, list[dict]] = {}
    for name, runs in raw.items():
        if not isinstance(runs, list):
            raise ValueError(f"Params entry for '{name}' must be a list of parameter objects, got {type(runs).__name__}")
        for run in runs:
            if not isinstance(run, dict):
                raise ValueError(f"Params entry for '{name}' must be a list of objects, got {run!r}")
        normalized[name] = runs
    return normalized


def parse_param_arg(values: list[str] | None) -> dict[str, str] | None:
    """Parse repeatable --param NAME=VALUE (each may itself be comma-separated,
    e.g. --param 'RegionId=5,Status=Active') into a single {name: value} dict."""
    if not values:
        return None
    params: dict[str, str] = {}
    for v in values:
        for pair in v.split(","):
            pair = pair.strip()
            if not pair:
                continue
            if "=" not in pair:
                raise ValueError(f"Invalid --param entry '{pair}', expected NAME=VALUE")
            name, val = pair.split("=", 1)
            params[name.strip()] = val.strip()
    return params or None


# --------------------------------------------------------------------------
# Expectations: validate that observed Added/Updated/Deleted differences
# match a requirement's list of intended changes.
# --------------------------------------------------------------------------

def load_expectations(path: Path) -> dict[str, list[dict]]:
    """Load a JSON file mapping query name -> list of expected changes.
    Each expectation is one of:
      {"type": "update", "key": {"CustomerId": 5}, "column": "Amount",
       "from": 20, "to": 99, "reason": "JIRA-123"}
      {"type": "add", "match": {"Region": "APAC"}, "reason": "JIRA-124"}
      {"type": "delete", "match": {"Status": "Deprecated"}, "reason": "JIRA-125"}
    See expectations.example.json."""
    raw = json.loads(path.read_text(encoding="utf-8"))
    normalized: dict[str, list[dict]] = {}
    for name, items in raw.items():
        cleaned = []
        for item in items:
            if item.get("type") not in ("update", "add", "delete"):
                raise ValueError(
                    f"Expectation for '{name}' has missing/invalid 'type' (must be update/add/delete): {item}"
                )
            cleaned.append(item)
        normalized[name] = cleaned
    return normalized


def _loose_equal(a, b) -> bool:
    """Value equality tolerant of int/float/Decimal/str type differences
    that commonly arise between JSON-authored expectations and SQL results."""
    a_na = a is None or (isinstance(a, float) and pd.isna(a))
    b_na = b is None or (isinstance(b, float) and pd.isna(b))
    if a_na and b_na:
        return True
    if a_na != b_na:
        return False
    try:
        if float(a) == float(b):
            return True
    except (TypeError, ValueError):
        pass
    return str(a) == str(b)


def _matches_criteria(row: dict, criteria: dict) -> bool:
    return all(_loose_equal(row.get(col), val) for col, val in criteria.items())


def _ensure_validation_columns(result: dict) -> None:
    """Add "_validation"/"_reason" (Added/Deleted) and "validation"/"reason"
    (Updated changed-cells), defaulted to Unexpected, if not already present.
    Safe to call from either validation source (changed-rows table or
    expectations.json) in any order -- never overwrites an existing tag, so
    whichever source runs first doesn't get clobbered by the second."""
    for df_name in ("added_rows", "deleted_rows"):
        df = result[df_name]
        if "_validation" not in df.columns:
            df = df.copy()
            df["_validation"] = "Unexpected"
            df["_reason"] = ""
            result[df_name] = df
    for rec in result["updated_rows"]:
        for info in rec.values():
            if info.get("changed") and "validation" not in info:
                info["validation"] = "Unexpected"
                info["reason"] = ""


def _finalize_validation(result: dict) -> None:
    """Compute the aggregate unexpected/missing counts and validation_status
    after all validation sources (changed-rows table, expectations.json)
    have had a chance to tag the diff. Call once, after both."""
    checked = result.get("expectations_checked", False) or result.get("changed_rows_checked", False)
    result["validation_checked"] = checked
    result.setdefault("missing_expectations", [])
    result.setdefault("missing_expected_count", 0)
    if not checked:
        result["unexpected_count"] = 0
        result["validation_status"] = "Not checked"
        return

    added_df = result["added_rows"]
    deleted_df = result["deleted_rows"]
    unexpected_added = (int(added_df.loc[added_df["_validation"] == "Unexpected", "_occurrences"].sum())
                         if "_validation" in added_df.columns and not added_df.empty else 0)
    unexpected_deleted = (int(deleted_df.loc[deleted_df["_validation"] == "Unexpected", "_occurrences"].sum())
                           if "_validation" in deleted_df.columns and not deleted_df.empty else 0)
    unexpected_updated = sum(
        1 for rec in result["updated_rows"] for info in rec.values()
        if info.get("changed") and info.get("validation") == "Unexpected"
    )
    result["unexpected_count"] = unexpected_added + unexpected_deleted + unexpected_updated
    missing_n = result["missing_expected_count"]

    if result["unexpected_count"] == 0 and missing_n == 0:
        result["validation_status"] = "All validated"
    else:
        parts = []
        if result["unexpected_count"]:
            parts.append(f"{result['unexpected_count']} unexpected")
        if missing_n:
            parts.append(f"{missing_n} missing")
        result["validation_status"] = ", ".join(parts)


def _local_columns_for_mapping(result: dict) -> list[str]:
    """Best-guess set of this query's own columns to try auto-mapping
    against a changed-rows table when no explicit mapping is given: the key
    columns in keyed mode, otherwise whatever columns its Added/Deleted
    tables have (multiset mode has no key)."""
    if result.get("key_columns"):
        return result["key_columns"]
    for name in ("added_rows", "deleted_rows"):
        df = result.get(name)
        if df is not None and len(df.columns):
            return [c for c in df.columns
                    if c not in ("_occurrences", "_validation", "_reason", "_manual_status", "_manual_validated")]
    return []


def _auto_map_columns(local_cols: list[str], remote_cols: list[str]) -> dict[str, str]:
    """Fallback mapping when no explicit changed_rows_map is configured:
    local columns that share the exact same name in the changed-rows table
    are auto-matched; anything else is left unmapped."""
    remote_set = set(remote_cols)
    return {c: c for c in local_cols if c in remote_set}


def apply_changed_rows_validation(result: dict, changed_rows_df: pd.DataFrame | None,
                                   key_map: dict[str, str] | None, reason_column: str | None,
                                   matched_tracker: set | None) -> None:
    """Cross-reference this query's Added/Updated/Deleted diff against a
    "changed rows" table -- the canonical list of rows a requirement says
    were actually touched. Tags each diff item Expected (row's mapped key
    values are present in changed_rows_df) or leaves it Unexpected.
    `matched_tracker`, shared across every query in the run, accumulates the
    index of every changed_rows_df row matched by ANY query, so the caller
    can report claimed changes that were never observed anywhere."""
    result["changed_rows_checked"] = False
    if changed_rows_df is None or changed_rows_df.empty:
        return

    effective_map = key_map or _auto_map_columns(_local_columns_for_mapping(result), list(changed_rows_df.columns))
    if not effective_map:
        return  # nothing we can cross-reference this query's diff against

    result["changed_rows_checked"] = True
    _ensure_validation_columns(result)

    def find_matches(local_row: dict):
        criteria = {remote_col: local_row.get(local_col) for local_col, remote_col in effective_map.items()}
        mask = changed_rows_df.apply(lambda r: _matches_criteria(r.to_dict(), criteria), axis=1)
        return changed_rows_df.index[mask]

    def reason_for(idxs) -> str:
        if reason_column and reason_column in changed_rows_df.columns and len(idxs):
            return _fmt_value(changed_rows_df.loc[idxs[0], reason_column])
        return "Matches a row in the changed-rows table"

    for df_name in ("added_rows", "deleted_rows"):
        df = result[df_name]
        if df.empty:
            continue
        for i in df.index:
            idxs = find_matches(df.loc[i].to_dict())
            if len(idxs):
                if matched_tracker is not None:
                    matched_tracker.update(idxs.tolist())
                if df.at[i, "_validation"] != "Expected":
                    df.at[i, "_validation"] = "Expected"
                    df.at[i, "_reason"] = reason_for(idxs)

    for rec in result["updated_rows"]:
        key_row = {c: rec[c]["prod"] for c in effective_map if c in rec}
        if not key_row:
            continue
        idxs = find_matches(key_row)
        if len(idxs):
            if matched_tracker is not None:
                matched_tracker.update(idxs.tolist())
            r = reason_for(idxs)
            for info in rec.values():
                if info.get("changed") and info.get("validation") != "Expected":
                    info["validation"] = "Expected"
                    info["reason"] = r


def apply_expectations(result: dict, expectations: list[dict] | None) -> None:
    """Cross-reference a query's Added/Updated/Deleted diff (already computed
    by compare_dataframes) against a manually-authored `expectations` list.
    Additive with apply_changed_rows_validation: only upgrades a diff item
    from Unexpected to Expected, never the reverse -- so it's safe to use
    either or both sources together, in either order. Adds
    result["missing_expectations"] for expected changes never observed."""
    result["expectations_checked"] = bool(expectations)
    if not expectations:
        return

    _ensure_validation_columns(result)
    added_df = result["added_rows"]
    deleted_df = result["deleted_rows"]

    missing = []

    for exp in expectations:
        etype = exp["type"]
        reason = exp.get("reason", "")

        if etype == "update":
            if result["mode"] != "keyed":
                missing.append({**exp, "why": "not_applicable",
                                 "detail": "Query has no key configured; update expectations can't be checked "
                                           "without one (add a key via keys.json or --key)."})
                continue
            key_cols = result["key_columns"]
            col = exp.get("column")
            matched_any = False
            for rec in result["updated_rows"]:
                if not _matches_criteria({k: rec[k]["prod"] for k in key_cols}, exp.get("key", {})):
                    continue
                matched_any = True
                info = rec.get(col)
                if info is None:
                    missing.append({**exp, "why": "not_found",
                                     "detail": f"Column '{col}' not present in this query's results."})
                elif not info["changed"]:
                    missing.append({**exp, "why": "not_changed",
                                     "detail": f"Key matched but '{col}' did not change "
                                               f"(value: {_fmt_value(info['prod'])})."})
                elif _loose_equal(info["prod"], exp.get("from")) and _loose_equal(info["ppe"], exp.get("to")):
                    info["validation"] = "Expected"
                    info["reason"] = reason
                else:
                    missing.append({**exp, "why": "value_mismatch",
                                     "detail": f"'{col}' changed from {_fmt_value(info['prod'])} to "
                                               f"{_fmt_value(info['ppe'])}, not {exp.get('from')!r} to "
                                               f"{exp.get('to')!r} as expected."})
            if not matched_any:
                key_criteria = exp.get("key", {})
                if not deleted_df.empty and deleted_df.apply(lambda row: _matches_criteria(row.to_dict(), key_criteria), axis=1).any():
                    missing.append({**exp, "why": "row_deleted",
                                     "detail": "Key found among Deleted rows instead of Updated -- the whole row "
                                               "was removed, not just this column."})
                elif not added_df.empty and added_df.apply(lambda row: _matches_criteria(row.to_dict(), key_criteria), axis=1).any():
                    missing.append({**exp, "why": "row_added",
                                     "detail": "Key found among Added rows instead of Updated -- looks like a new "
                                               "row, not a column update."})
                else:
                    missing.append({**exp, "why": "not_found",
                                     "detail": "No row with this key changed at all -- the value may already "
                                               "match, or the key doesn't exist in either environment."})

        elif etype in ("add", "delete"):
            df = added_df if etype == "add" else deleted_df
            match_criteria = exp.get("match", {})
            if df.empty:
                missing.append({**exp, "why": "not_found", "detail": f"No {etype}ed rows at all for this query."})
                continue
            mask = df.apply(lambda row: _matches_criteria(row.to_dict(), match_criteria), axis=1)
            if mask.any():
                df.loc[mask, "_validation"] = "Expected"
                df.loc[mask, "_reason"] = reason
            else:
                missing.append({**exp, "why": "not_found", "detail": f"No {etype}ed row matches {match_criteria}."})
        else:
            missing.append({**exp, "why": "invalid_type", "detail": f"Unknown expectation type '{etype}'."})

    result["added_rows"] = added_df
    result["deleted_rows"] = deleted_df
    result["missing_expectations"] = missing
    result["missing_expected_count"] = len(missing)


# --------------------------------------------------------------------------
# Manual validation: a human sign-off layer on top of the automatic
# Expected/Unexpected classification. Independent of it -- a row can be
# "Unexpected" per the changed-rows table/expectations but still manually
# validated (a human decided it's fine), or vice versa.
# --------------------------------------------------------------------------

def _diff_row_id(query_name: str, section: str, id_columns: list[str], values: dict) -> str:
    """Deterministic ID for one diff row, stable across report re-runs as
    long as the underlying row's identifying values don't change. Used to
    match a row to a previously-saved validated.json entry, and as the
    HTML Reviewed dropdown's data-id for export."""
    parts = "&".join(f"{c}={_fmt_value(values.get(c))}" for c in id_columns)
    return f"{query_name}::{section}::{parts}"


def load_validated(path: Path) -> dict[str, set[str]]:
    """Load a validated.json file (as exported by the HTML report's "Save
    validation" button): {"validated_ids": [...], "failed_ids": [...]}
    (each a "query::section::k=v" id). A row absent from both is "pending"
    -- not yet reviewed, as distinct from "failed" (reviewed and rejected)."""
    raw = json.loads(path.read_text(encoding="utf-8"))
    return {"validated": set(raw.get("validated_ids", [])), "failed": set(raw.get("failed_ids", []))}


def apply_manual_validation(result: dict, query_name: str, manual_review: dict[str, set[str]] | None) -> None:
    """Tag each Added/Deleted row and each Updated row with its manual review
    status -- "pending" (default), "validated", or "failed" (looked up by
    _diff_row_id in `manual_review`'s "validated"/"failed" id sets) -- and
    roll that up to a per-section and per-query status."""
    validated_ids = (manual_review or {}).get("validated", set())
    failed_ids = (manual_review or {}).get("failed", set())
    id_columns = _local_columns_for_mapping(result)

    def status_for(row_id: str) -> str:
        if row_id in failed_ids:
            return "failed"
        if row_id in validated_ids:
            return "validated"
        return "pending"

    added_df = result["added_rows"]
    deleted_df = result["deleted_rows"]
    for df, section in ((added_df, "added"), (deleted_df, "deleted")):
        if df.empty:
            df["_manual_status"] = pd.Series(dtype=object)
            continue
        df["_manual_status"] = [
            status_for(_diff_row_id(query_name, section, id_columns, df.loc[i].to_dict()))
            for i in df.index
        ]

    updated_statuses = []
    for rec in result["updated_rows"]:
        values = {c: rec[c]["prod"] for c in id_columns if c in rec}
        updated_statuses.append(status_for(_diff_row_id(query_name, "updated", id_columns, values)))
    result["updated_manual_status"] = updated_statuses

    def counts(statuses) -> tuple[int, int, int]:
        total = len(statuses)
        validated = sum(1 for s in statuses if s == "validated")
        failed = sum(1 for s in statuses if s == "failed")
        return total, validated, failed

    a_total, a_val, a_fail = counts(list(added_df["_manual_status"]) if not added_df.empty else [])
    d_total, d_val, d_fail = counts(list(deleted_df["_manual_status"]) if not deleted_df.empty else [])
    u_total, u_val, u_fail = counts(updated_statuses)

    def section_status(total, validated, failed) -> str:
        if total == 0:
            return "validated"  # empty section counts as trivially validated
        if failed:
            return "failed"
        return "validated" if validated == total else "pending"

    result["section_status"] = {
        "added": section_status(a_total, a_val, a_fail),
        "updated": section_status(u_total, u_val, u_fail),
        "deleted": section_status(d_total, d_val, d_fail),
    }
    result["query_diff_item_count"] = a_total + d_total + u_total
    result["query_validated_item_count"] = a_val + d_val + u_val
    result["query_failed_item_count"] = a_fail + d_fail + u_fail
    result["query_fully_validated"] = (
        result["query_diff_item_count"] == 0
        or result["query_validated_item_count"] == result["query_diff_item_count"]
    )
    result["query_has_failures"] = result["query_failed_item_count"] > 0


# --------------------------------------------------------------------------
# Query discovery / execution
# --------------------------------------------------------------------------

def _category_for(path: Path, queries_dir: Path) -> str:
    """A query's category for report grouping: the name of its immediate
    subfolder under queries_dir, or "" if it sits directly in queries_dir
    (or outside it entirely, e.g. an absolute --file path elsewhere)."""
    try:
        rel_parts = path.resolve().relative_to(queries_dir.resolve()).parts
    except ValueError:
        return ""
    return rel_parts[0] if len(rel_parts) > 1 else ""


def discover_query_files(queries_dir: Path, single_file: str | None) -> list[tuple[str, Path]]:
    """Returns (category, path) pairs -- category is the query's immediate
    subfolder under queries_dir ("" for queries directly in queries_dir),
    used to group related queries into their own report table. Queries
    directly in queries_dir are listed first, then each subfolder's queries
    (alphabetically within each group)."""
    if single_file:
        p = Path(single_file)
        if not p.is_absolute() and not p.exists():
            p = queries_dir / single_file
        if not p.exists():
            raise FileNotFoundError(f"SQL file not found: {single_file}")
        return [(_category_for(p, queries_dir), p)]

    if not queries_dir.exists():
        raise FileNotFoundError(f"Queries directory not found: {queries_dir}")

    by_category: dict[str, list[Path]] = {}
    for p in queries_dir.rglob("*.sql"):
        by_category.setdefault(_category_for(p, queries_dir), []).append(p)

    pairs: list[tuple[str, Path]] = []
    for category in sorted(by_category, key=lambda c: (c != "", c)):
        for p in sorted(by_category[category]):
            pairs.append((category, p))
    return pairs


def process_query_file(path: Path, prod_conn_str: str, ppe_conn_str: str, key_columns: list[str] | None = None,
                        expectations: list[dict] | None = None, changed_rows_df: pd.DataFrame | None = None,
                        changed_rows_map: dict[str, str] | None = None, changed_rows_reason_column: str | None = None,
                        changed_rows_tracker: set | None = None,
                        manual_review: dict[str, set[str]] | None = None,
                        params: dict | None = None, display_name: str | None = None) -> dict:
    name = display_name or path.stem
    sql_text = path.read_text(encoding="utf-8")
    entry = {"name": name, "file": str(path), "key_columns": key_columns, "params": params}

    if params:
        try:
            sql_text = render_query(sql_text, params)
        except ValueError as e:
            entry["status"] = "ERROR"
            entry["error"] = str(e)
            entry["sql"] = sql_text
            return entry
    entry["sql"] = sql_text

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
    apply_changed_rows_validation(entry, changed_rows_df, changed_rows_map, changed_rows_reason_column, changed_rows_tracker)
    apply_expectations(entry, expectations)
    _finalize_validation(entry)
    apply_manual_validation(entry, name, manual_review)
    return entry


# --------------------------------------------------------------------------
# Excel report -- one sheet, per-query rows collapsed into a native Excel
# row group (outline). Only the summary row per query is visible until the
# +/- in the row-header gutter is clicked to expand it.
# --------------------------------------------------------------------------

def generate_excel_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str,
                           changed_rows_summary: dict | None = None, validation_summary: dict | None = None):
    # Note: validation_summary (aggregate counts computed in main()) isn't needed here for display --
    # the Excel report computes its rollups live, via COUNTIF formulas over the "Validated?" dropdown
    # cells written below, so the banner/section/query rollups stay in sync as the user edits dropdowns
    # in Excel itself (no macro, no re-run of the script required). It's accepted as a parameter purely
    # to keep this function's signature symmetric with generate_html_report's.
    from openpyxl import Workbook
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter
    from openpyxl.utils.dataframe import dataframe_to_rows
    from openpyxl.worksheet.datavalidation import DataValidation

    header_fill = PatternFill(start_color="305496", end_color="305496", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    mismatch_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
    match_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    error_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    changed_cell_fill = PatternFill(start_color="FFF6D8", end_color="FFF6D8", fill_type="solid")  # not checked
    expected_cell_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # validated
    unexpected_cell_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # needs review
    validated_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")  # Reviewed rollup: all done
    pending_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")  # Reviewed rollup: not yet
    failed_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")  # Reviewed rollup: has failure(s)
    old_font = InlineFont(strike=True, color="B30000")
    new_font = InlineFont(b=True, color="1A7A1A")

    # ---- Manual-validation dropdown / live-rollup plumbing -----------------
    # Every Added/Updated/Deleted data row gets a "Validated?" dropdown cell
    # (Pending/Validated/Failed) appended after its normal columns. As each
    # table is written we record (column_index, first_row, last_row) for its
    # block of dropdown cells; those ranges feed COUNTIF-based formulas for
    # the section title, the query's "Reviewed" summary cell, and the
    # sheet-wide banner -- all of which recompute live in Excel as dropdowns
    # are edited, no macro needed.
    dv_cells = []

    def countif_parts(ranges, value):
        return [f'COUNTIF({get_column_letter(c)}{a}:{get_column_letter(c)}{b},"{value}")' for c, a, b in ranges]

    def sum_expr(parts):
        return "(" + "+".join(parts) + ")" if parts else "0"

    def reviewed_cell_formula(ranges):
        if not ranges:
            return None
        validated_expr = sum_expr(countif_parts(ranges, "Validated"))
        failed_expr = sum_expr(countif_parts(ranges, "Failed"))
        total_expr = sum_expr(countif_parts(ranges, "Validated") + countif_parts(ranges, "Pending")
                               + countif_parts(ranges, "Failed"))
        return (f'=IF({failed_expr}>0,{validated_expr}&" / "&{total_expr}&" ("&{failed_expr}&" failed)",'
                f'{validated_expr}&" / "&{total_expr})')

    def all_validated_cf_formula(ranges):
        if not ranges:
            return "TRUE"
        validated_expr = sum_expr(countif_parts(ranges, "Validated"))
        total_expr = sum_expr(countif_parts(ranges, "Validated") + countif_parts(ranges, "Pending")
                               + countif_parts(ranges, "Failed"))
        return f'AND({total_expr}>0,{validated_expr}={total_expr})'

    def has_failures_cf_formula(ranges):
        if not ranges:
            return "FALSE"
        return f'{sum_expr(countif_parts(ranges, "Failed"))}>0'

    def overall_banner_formula(ranges):
        if not ranges:
            return '="Manual validation: no differences found -- nothing to validate."'
        validated_expr = sum_expr(countif_parts(ranges, "Validated"))
        failed_expr = sum_expr(countif_parts(ranges, "Failed"))
        total_expr = sum_expr(countif_parts(ranges, "Validated") + countif_parts(ranges, "Pending")
                               + countif_parts(ranges, "Failed"))
        return (
            f'=IF({total_expr}=0,"Manual validation: no differences found -- nothing to validate.",'
            f'IF({failed_expr}>0,{failed_expr}&" item(s) failed validation -- "&{validated_expr}&" / "&{total_expr}'
            f'&" validated.",'
            f'IF({validated_expr}={total_expr},"Manual validation: all "&{total_expr}&" difference(s) validated.",'
            f'{validated_expr}&" / "&{total_expr}&" difference(s) validated -- "&({total_expr}-{validated_expr})'
            f'&" pending review.")))'
        )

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
    ws.append(["Manual validation: calculating…"])
    banner_row = ws.max_row
    ws.cell(row=banner_row, column=1).font = Font(bold=True, size=12)
    ws.cell(row=banner_row, column=1).fill = pending_fill
    ws.append([f"Generated: {dt.datetime.now().isoformat(timespec='seconds')}   |   "
               f"Added = in {ppe_label}, not {prod_label}.  Updated = value changed (struck-through old → new).  "
               f"Deleted = in {prod_label}, not {ppe_label}.   Click the +/- in the row gutter to expand a query.   "
               "Set each row's Validated? dropdown to Validated once confirmed correct, or Failed if it's wrong."])
    ws.append([])

    summary_headers = ["Query", "Status", "Mode", "Key Columns", f"{prod_label} Rows", f"{ppe_label} Rows",
                        "Added", "Updated", "Deleted", "Differences", "Validation", "Reviewed", "Error"]
    ws.append(summary_headers)
    reviewed_col_idx = summary_headers.index("Reviewed") + 1
    for cell in ws[ws.max_row]:
        cell.fill = header_fill
        cell.font = header_font

    def write_plain_table(df, level, editable=False):
        if df is None or df.empty:
            ws.append(["(none)"])
            set_outline(ws.max_row, level)
            return None
        display_cols = [c for c in df.columns if c != "_manual_status"]
        validated_col = len(display_cols) + 1 if editable else None
        df_display = df[display_cols]
        data_start = None
        for i, row in enumerate(dataframe_to_rows(df_display, index=False, header=True)):
            row = list(row)
            if editable:
                row.append("Validated?" if i == 0 else None)
            ws.append(row)
            r = ws.max_row
            set_outline(r, level)
            if i == 0:
                for cell in ws[r]:
                    cell.fill = header_fill
                    cell.font = header_font
                data_start = r + 1
        data_end = ws.max_row
        if not editable:
            return None
        status_fill = {"validated": validated_fill, "failed": failed_fill, "pending": pending_fill}
        for offset, (_, src_row) in enumerate(df.iterrows()):
            vcell = ws.cell(row=data_start + offset, column=validated_col)
            status = src_row.get("_manual_status", "pending")
            vcell.value = status.capitalize()
            vcell.fill = status_fill.get(status, pending_fill)
            dv_cells.append(vcell)
        return (validated_col, data_start, data_end)

    def write_updated_table(updated_rows, key_columns, non_key_cols, level, manual_status=None, editable=False):
        if not updated_rows:
            ws.append(["(none)"])
            set_outline(ws.max_row, level)
            return None
        display_cols = list(key_columns) + list(non_key_cols)
        validated_col = len(display_cols) + 1 if editable else None
        header = list(display_cols) + (["Validated?"] if editable else [])
        ws.append(header)
        r = ws.max_row
        set_outline(r, level)
        for cell in ws[r]:
            cell.fill = header_fill
            cell.font = header_font
        data_start = ws.max_row + 1
        for idx, rec in enumerate(updated_rows):
            ws.append([None] * len(header))
            r = ws.max_row
            set_outline(r, level)
            for ci, col in enumerate(display_cols, start=1):
                info = rec[col]
                c = ws.cell(row=r, column=ci)
                if info["changed"]:
                    c.value = diff_rich_text(info["prod"], info["ppe"])
                    validation = info.get("validation")
                    if validation == "Expected":
                        c.fill = expected_cell_fill
                        c.comment = Comment(f"Expected: {info.get('reason') or '(no reason given)'}", "compare_sql.py")
                    elif validation == "Unexpected":
                        c.fill = unexpected_cell_fill
                        c.comment = Comment("Unexpected -- not found in the changed-rows table or expectations. "
                                            "Needs review.", "compare_sql.py")
                    else:
                        c.fill = changed_cell_fill
                else:
                    c.value = _fmt_value(info["prod"])
            if editable:
                vcell = ws.cell(row=r, column=validated_col)
                status = manual_status[idx] if manual_status and idx < len(manual_status) else "pending"
                status_fill = {"validated": validated_fill, "failed": failed_fill, "pending": pending_fill}
                vcell.value = status.capitalize()
                vcell.fill = status_fill.get(status, pending_fill)
                dv_cells.append(vcell)
        data_end = ws.max_row
        if editable:
            return (validated_col, data_start, data_end)
        return None

    def write_subsection_title(text, level):
        ws.append([text])
        set_outline(ws.max_row, level)
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
        return ws.max_row

    if changed_rows_summary:
        cr = changed_rows_summary
        ws.append([f"Changed-rows coverage ({cr['source']}, {cr['env']}): {cr['matched']} of {cr['total']} "
                   "claimed change(s) observed in at least one query's diff below"])
        ws.cell(row=ws.max_row, column=1).font = Font(bold=True)
        if not cr["unmatched_df"].empty:
            write_subsection_title(
                f"Claimed changes never observed in any query's diff ({len(cr['unmatched_df'])}) "
                "-- may mean the deployment didn't take effect, or none of these queries cover that data", 0)
            write_plain_table(cr["unmatched_df"], 0)
        ws.append([])

    all_query_ranges = []

    # A query's category (its immediate subfolder under queries_dir, set in main()) gets its own bold title row
    # separating it from the next category's queries -- only when more than one category is actually in play,
    # so a plain queries_dir/ with no subfolders looks exactly as it did before this existed.
    multi_category = len({r.get("category", "") for r in results}) > 1
    current_category = object()  # sentinel that can't equal any real category string, forces the first heading

    for r in results:
        category = r.get("category", "")
        if multi_category and category != current_category:
            current_category = category
            ws.append([category or "Uncategorized"])
            ws.cell(row=ws.max_row, column=1).font = Font(bold=True, size=13, color="305496")
            ws.append([])

        if r.get("status") == "ERROR":
            ws.append([r["name"], "ERROR", "", "", "", "", "", "", "", "", "", "", r.get("error", "")])
            fill = error_fill
            for cell in ws[ws.max_row]:
                cell.fill = fill
            ws.append([])
            continue

        ws.append([
            r["name"], r["status"], r["mode"], ", ".join(r.get("key_columns") or []) or "(none)",
            r["prod_row_count"], r["ppe_row_count"], r["added_count"], r["updated_count"], r["deleted_count"],
            r["diff_count"], r["validation_status"], None, "",
        ])
        summary_row = ws.max_row
        fill = match_fill if r["status"] == "MATCH" else mismatch_fill
        for cell in ws[ws.max_row]:
            cell.fill = fill

        if not r["schema_match"]:
            write_subsection_title(
                f"Schema mismatch -- {prod_label}-only columns: {', '.join(r['prod_only_columns']) or '(none)'}; "
                f"{ppe_label}-only columns: {', '.join(r['ppe_only_columns']) or '(none)'}", 1)

        query_ranges = []

        added_title_row = write_subsection_title(f"Added ({r['added_count']}) -- in {ppe_label}, not in {prod_label}", 1)
        added_range = write_plain_table(r["added_rows"], 2, editable=True)
        if added_range:
            query_ranges.append(added_range)
            ws.conditional_formatting.add(
                f"A{added_title_row}", FormulaRule(formula=[all_validated_cf_formula([added_range])], fill=validated_fill))
            ws.conditional_formatting.add(
                f"A{added_title_row}", FormulaRule(formula=[has_failures_cf_formula([added_range])], fill=failed_fill))

        updated_title_row = write_subsection_title(
            f"Updated ({r['updated_count']})"
            + ("" if r["mode"] == "keyed" else " -- N/A (no key; changes appear as Added+Deleted pairs)"), 1)
        if r["mode"] == "keyed":
            updated_range = write_updated_table(r["updated_rows"], r["key_columns"], r["non_key_columns"], 2,
                                                 manual_status=r.get("updated_manual_status"), editable=True)
            if updated_range:
                query_ranges.append(updated_range)
                ws.conditional_formatting.add(
                    f"A{updated_title_row}",
                    FormulaRule(formula=[all_validated_cf_formula([updated_range])], fill=validated_fill))
                ws.conditional_formatting.add(
                    f"A{updated_title_row}",
                    FormulaRule(formula=[has_failures_cf_formula([updated_range])], fill=failed_fill))
        else:
            ws.append(["(none)"])
            set_outline(ws.max_row, 2)

        deleted_title_row = write_subsection_title(f"Deleted ({r['deleted_count']}) -- in {prod_label}, not in {ppe_label}", 1)
        deleted_range = write_plain_table(r["deleted_rows"], 2, editable=True)
        if deleted_range:
            query_ranges.append(deleted_range)
            ws.conditional_formatting.add(
                f"A{deleted_title_row}", FormulaRule(formula=[all_validated_cf_formula([deleted_range])], fill=validated_fill))
            ws.conditional_formatting.add(
                f"A{deleted_title_row}", FormulaRule(formula=[has_failures_cf_formula([deleted_range])], fill=failed_fill))

        if r["mode"] == "keyed" and not r["duplicate_keys"].empty:
            write_subsection_title("Non-unique keys (row counts per side; extra rows folded into Added/Deleted above)", 1)
            write_plain_table(r["duplicate_keys"], 2)

        if r.get("missing_expectations"):
            write_subsection_title(
                f"Missing expected changes ({len(r['missing_expectations'])}) -- listed in the requirement "
                "but not observed in this diff", 1)
            missing_df = pd.DataFrame(
                [{"type": m["type"], "reason": m.get("reason", ""), "why": m["why"], "detail": m["detail"]}
                 for m in r["missing_expectations"]]
            )
            write_plain_table(missing_df, 2)

        reviewed_formula = reviewed_cell_formula(query_ranges)
        rc = ws.cell(row=summary_row, column=reviewed_col_idx)
        if reviewed_formula:
            rc.value = reviewed_formula
            rc.fill = pending_fill
            ws.conditional_formatting.add(
                f"{get_column_letter(reviewed_col_idx)}{summary_row}",
                FormulaRule(formula=[all_validated_cf_formula(query_ranges)], fill=validated_fill))
            ws.conditional_formatting.add(
                f"{get_column_letter(reviewed_col_idx)}{summary_row}",
                FormulaRule(formula=[has_failures_cf_formula(query_ranges)], fill=failed_fill))
        else:
            rc.value = "0 / 0"
        all_query_ranges.extend(query_ranges)

        ws.append([])

    banner_cell = ws.cell(row=banner_row, column=1)
    banner_cell.value = overall_banner_formula(all_query_ranges)
    ws.conditional_formatting.add(
        f"A{banner_row}", FormulaRule(formula=[all_validated_cf_formula(all_query_ranges)], fill=validated_fill))
    ws.conditional_formatting.add(
        f"A{banner_row}", FormulaRule(formula=[has_failures_cf_formula(all_query_ranges)], fill=failed_fill))

    if dv_cells:
        dv = DataValidation(type="list", formula1='"Pending,Validated,Failed"', allow_blank=False)
        dv.error = "Choose Pending, Validated, or Failed from the dropdown."
        dv.errorTitle = "Invalid entry"
        ws.add_data_validation(dv)
        for cell in dv_cells:
            dv.add(cell)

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


def _bulk_toolbar_html(container_id: str | None, extra_class: str = "", label: str = "Bulk:") -> str:
    """Select-all/clear plus Validate/Fail/Reset buttons that act on whichever rows' Select checkbox is
    currently checked within `container_id` (the whole document if None) -- the alternative to clicking each of
    potentially hundreds of rows' Reviewed dropdown individually. Unlike an implicit "pending-only" rule, this
    always acts on exactly what's checked, so Validate then Fail then Reset can be applied to the same selection
    in any order without needing to undo anything in between."""
    scope_arg = f"'{container_id}'" if container_id else "null"
    return (
        f"<div class='bulk-toolbar {extra_class}'><span class='bulk-label'>{html.escape(label)}</span>"
        f"<button type='button' onclick=\"bulkSelectAll({scope_arg}, true)\">Select all</button>"
        f"<button type='button' onclick=\"bulkSelectAll({scope_arg}, false)\">Clear selection</button>"
        "<span class='bulk-sep'>|</span>"
        f"<button type='button' onclick=\"bulkSetSelected({scope_arg}, 'validated')\">Validate selected</button>"
        f"<button type='button' onclick=\"bulkSetSelected({scope_arg}, 'failed')\">Fail selected</button>"
        f"<button type='button' onclick=\"bulkSetSelected({scope_arg}, 'pending')\">Reset selected</button></div>"
    )


def _review_select_html(row_id: str, query_name: str, status: str, locked: bool) -> str:
    """Tri-state Reviewed control for one diff row: Pending (not yet looked
    at) / Validated (confirmed correct) / Failed (confirmed wrong) -- a
    checkbox can't distinguish "not reviewed" from "reviewed and rejected",
    which is exactly the distinction this needs to carry."""
    status = status if status in ("pending", "validated", "failed") else "pending"
    behavior = " disabled" if locked else " onchange='onValidateChange(this)'"
    options = "".join(
        f"<option value='{v}'{' selected' if v == status else ''}>{label}</option>"
        for v, label in (("pending", "Pending"), ("validated", "Validated"), ("failed", "Failed"))
    )
    return (
        f"<td class='validate-cell'><select class='validate-select select-{status}' "
        f"data-id='{html.escape(row_id)}' data-query='{html.escape(query_name)}'{behavior}>{options}</select></td>"
    )


def _updated_table_html(updated_rows, key_columns, non_key_cols, manual_status=None,
                         query_name=None, id_columns=None, locked=False) -> str:
    if not updated_rows:
        return "<p>(none)</p>"
    interactive = query_name is not None and id_columns is not None
    show_select = interactive and not locked
    display_cols = list(key_columns) + list(non_key_cols)
    parts = ["<table><tr>"]
    if show_select:
        parts.append("<th><input type='checkbox' class='select-all-check' onchange='toggleSelectAll(this)' "
                      "title='Select all'></th>")
    if interactive:
        parts.append("<th>Reviewed</th>")
    parts += [f"<th>{html.escape(c)}</th>" for c in display_cols] + ["</tr>"]
    for idx, rec in enumerate(updated_rows):
        parts.append("<tr>")
        if interactive:
            values = {c: rec[c]["prod"] for c in id_columns if c in rec}
            row_id = _diff_row_id(query_name, "updated", id_columns, values)
            status = manual_status[idx] if manual_status and idx < len(manual_status) else "pending"
            if show_select:
                parts.append(f"<td class='select-cell'><input type='checkbox' class='row-select' "
                              f"data-id='{html.escape(row_id)}'></td>")
            parts.append(_review_select_html(row_id, query_name, status, locked))
        for col in display_cols:
            info = rec[col]
            if info["changed"]:
                validation = info.get("validation")
                if validation == "Expected":
                    cls = "changed-cell-expected"
                    title = html.escape(info.get("reason") or "Expected")
                elif validation == "Unexpected":
                    cls = "changed-cell-unexpected"
                    title = "Unexpected -- not found in the changed-rows table or expectations. Needs review."
                else:
                    cls = "changed-cell"
                    title = ""
                title_attr = f" title='{title}'" if title else ""
                parts.append(
                    f"<td class='{cls}'{title_attr}><span class='old-val'>{_html_fmt(info['prod'])}</span>"
                    f"<span class='new-val'>{_html_fmt(info['ppe'])}</span></td>"
                )
            else:
                parts.append(f"<td>{_html_fmt(info['prod'])}</td>")
        parts.append("</tr>")
    parts.append("</table>")
    return "".join(parts)


def _plain_table_html(df: pd.DataFrame, query_name: str | None = None, section: str | None = None,
                       id_columns: list[str] | None = None, locked: bool = False) -> str:
    """Like df.to_html(), but renders a _validation column as a colored
    badge instead of plain text, and -- when query_name/section/id_columns
    are given -- an interactive "Reviewed" Pending/Validated/Failed dropdown
    for manual sign-off (pre-set from the row's _manual_status)."""
    if df is None or df.empty:
        return "<p>(none)</p>"
    interactive = query_name is not None and section is not None and id_columns is not None
    show_select = interactive and not locked
    cols = [c for c in df.columns if c != "_manual_status"]
    parts = ["<table><tr>"]
    if show_select:
        parts.append("<th><input type='checkbox' class='select-all-check' onchange='toggleSelectAll(this)' "
                      "title='Select all'></th>")
    if interactive:
        parts.append("<th>Reviewed</th>")
    parts += [f"<th>{html.escape(str(c))}</th>" for c in cols] + ["</tr>"]
    for _, row in df.iterrows():
        parts.append("<tr>")
        if interactive:
            row_id = _diff_row_id(query_name, section, id_columns, row.to_dict())
            status = row.get("_manual_status", "pending")
            if show_select:
                parts.append(f"<td class='select-cell'><input type='checkbox' class='row-select' "
                              f"data-id='{html.escape(row_id)}'></td>")
            parts.append(_review_select_html(row_id, query_name, status, locked))
        for c in cols:
            v = row[c]
            if c == "_validation":
                badge_cls = "badge-expected" if v == "Expected" else "badge-unexpected"
                parts.append(f"<td><span class='{badge_cls}'>{html.escape(str(v))}</span></td>")
            else:
                parts.append(f"<td>{_html_fmt(v)}</td>")
        parts.append("</tr>")
    parts.append("</table>")
    return "".join(parts)


def _missing_expectations_html(missing: list[dict]) -> str:
    if not missing:
        return "<p>(none)</p>"
    parts = ["<table><tr><th>Type</th><th>Reason</th><th>Issue</th><th>Detail</th></tr>"]
    for m in missing:
        parts.append(
            "<tr><td>{}</td><td>{}</td><td>{}</td><td>{}</td></tr>".format(
                html.escape(m["type"]), html.escape(m.get("reason", "")),
                html.escape(m["why"]), html.escape(m["detail"]),
            )
        )
    parts.append("</table>")
    return "".join(parts)


def _overall_banner(validation_summary: dict | None) -> tuple[str, str]:
    """Server-rendered initial banner (text, css_class) (matches what the
    page's JS recomputes on load from the Reviewed dropdowns' state -- this
    is just the pre-JS/no-JS fallback so the report isn't blank before
    scripts run). Returns (text, "banner-ok" | "banner-pending" | "banner-issue")."""
    if not validation_summary or not validation_summary.get("total_items"):
        return "Overall status: no differences found -- nothing to validate.", "banner-ok"
    total = validation_summary["total_items"]
    validated = validation_summary["validated_items"]
    failed = validation_summary.get("failed_items", 0)
    if failed:
        return f"Overall status: {failed} item(s) failed validation -- {validated} / {total} validated.", "banner-issue"
    if validated == total:
        return f"Overall status: all {total} difference(s) manually validated.", "banner-ok"
    return (f"Overall status: {validated} / {total} difference(s) validated -- "
            f"{total - validated} still pending review.", "banner-pending")


def generate_html_report(results: list[dict], output_path: Path, prod_label: str, ppe_label: str,
                          changed_rows_summary: dict | None = None, validation_summary: dict | None = None,
                          locked: bool = False):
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
        .summary-row.query-validated td:nth-child(11) { background: #cfe9cf; }
        .summary-row.query-has-failures td:nth-child(11) { background: #fbe0e0; }
        .summary-row.has-diffs.query-validated td:nth-child(2) .status-text { text-decoration: line-through; opacity: .55; }
        .summary-row.has-diffs.query-validated td:nth-child(2)::after { content: " \\2713 Validated"; color: #1a7a1a;
                                                                          font-weight: 700; margin-left: 6px; }
        .summary-row.query-has-failures td:nth-child(2)::after { content: " \\26A0 Failed item(s)"; color: #b30000;
                                                                    font-weight: 700; margin-left: 6px; }
        .locked-note { color: #555; font-size: 13px; font-style: italic; }
        .sql-details { margin: 8px 0 14px 0; }
        .sql-details > summary { font-weight: 600; }
        .sql-block { background: #1e1e1e; color: #d4d4d4; padding: 10px 14px; border-radius: 4px;
                      font-family: Menlo, Consolas, monospace; font-size: 12px; overflow-x: auto;
                      white-space: pre-wrap; word-break: break-word; }
        .detail-block { margin: 4px 0 28px 0; padding: 4px 18px 14px 18px; border: 1px solid #ddd;
                         border-left: 4px solid #305496; border-radius: 4px; background: #fafafa; }
        details { margin: 8px 0; }
        details > summary { cursor: pointer; font-weight: 600; padding: 4px 0; }
        details > summary.section-ok { color: #1a7a1a; }
        details > summary.section-ok::after { content: " \\2713 validated"; font-weight: 600; }
        details > summary.section-failed { color: #b30000; }
        details > summary.section-failed::after { content: " \\2717 has failed item(s)"; font-weight: 600; }
        .changed-cell { background: #FFF6D8; }
        .changed-cell-expected { background: #d9ead3; }
        .changed-cell-unexpected { background: #fbe0e0; }
        .old-val { color: #b30000; text-decoration: line-through; margin-right: 6px; }
        .old-val::after { content: " \\2192 "; text-decoration: none; color: #555; }
        .new-val { color: #1a7a1a; font-weight: 700; }
        .null-val { color: #999; font-style: italic; }
        .badge-expected { background: #d9ead3; color: #1a7a1a; padding: 2px 8px; border-radius: 10px;
                           font-size: 12px; font-weight: 600; }
        .badge-unexpected { background: #fbe0e0; color: #b30000; padding: 2px 8px; border-radius: 10px;
                             font-size: 12px; font-weight: 600; }
        .validation-ok { color: #1a7a1a; font-weight: 600; }
        .validation-issue { color: #b30000; font-weight: 600; }
        .validation-none { color: #888; }
        .validate-cell { text-align: center; }
        .validate-select { font-size: 12px; padding: 2px 4px; border-radius: 4px; border: 1px solid #bbb;
                            cursor: pointer; }
        .validate-select.select-pending { background: #fff2cc; }
        .validate-select.select-validated { background: #d9ead3; }
        .validate-select.select-failed { background: #fbe0e0; }
        .banner { padding: 10px 16px; border-radius: 6px; font-weight: 700; font-size: 14px; margin: 10px 0 18px 0; }
        .banner-ok { background: #d9ead3; color: #1a7a1a; border: 1px solid #a9d5a9; }
        .banner-pending { background: #fff2cc; color: #8a6d00; border: 1px solid #e6cf7a; }
        .banner-issue { background: #fbe0e0; color: #b30000; border: 1px solid #eab3b3; }
        .toolbar { margin: 4px 0 14px 0; }
        .toolbar button { background: #305496; color: white; border: none; padding: 7px 14px; margin-right: 8px;
                            border-radius: 4px; font-size: 13px; cursor: pointer; }
        .toolbar button:hover { background: #24406f; }
        .bulk-toolbar { margin: 4px 0 10px 0; }
        .bulk-toolbar .bulk-label { font-size: 12px; color: #555; margin-right: 8px; }
        .bulk-toolbar .bulk-sep { color: #ccc; margin: 0 6px; }
        .bulk-toolbar button { background: #fff; color: #305496; border: 1px solid #305496; padding: 4px 10px;
                                 margin-right: 6px; border-radius: 4px; font-size: 12px; cursor: pointer; }
        .bulk-toolbar button:hover { background: #eef2fa; }
        .bulk-toolbar-query { padding: 8px 10px; background: #eef2fa; border-radius: 4px; }
        .select-cell { text-align: center; }
        .reviewed-col { white-space: nowrap; }
        .category-heading { margin: 26px 0 6px 0; padding-bottom: 4px; border-bottom: 2px solid #305496; }
        th.sortable-th { cursor: pointer; user-select: none; }
        th.sortable-th:hover { background: #24406f; }
        th.sortable-th.sorted-asc::after { content: " \\25B2"; font-size: 10px; }
        th.sortable-th.sorted-desc::after { content: " \\25BC"; font-size: 10px; }
    </style>
    """
    js = """
    <script>
    function toggleDetail(id) {
        // Accordion: only one query's detail block open at a time. Clicking
        // the already-open one closes it; clicking a different one closes
        // whatever was open and opens the new one.
        var el = document.getElementById(id);
        if (!el) return;
        var wasOpen = el.style.display === 'block';
        document.querySelectorAll('.detail-block').forEach(function(d) { d.style.display = 'none'; });
        el.style.display = wasOpen ? 'none' : 'block';
    }

    function computeRollups() {
        var totalItems = 0, totalValidated = 0, totalFailed = 0;
        document.querySelectorAll('.detail-block').forEach(function(block) {
            var idx = block.getAttribute('data-index');
            var selects = block.querySelectorAll('.validate-select');
            var qTotal = selects.length, qValidated = 0, qFailed = 0;
            selects.forEach(function(s) {
                if (s.value === 'validated') qValidated++;
                else if (s.value === 'failed') qFailed++;
            });
            var qPending = qTotal - qValidated - qFailed;
            totalItems += qTotal;
            totalValidated += qValidated;
            totalFailed += qFailed;

            block.querySelectorAll('.section-details').forEach(function(sec) {
                var secSelects = sec.querySelectorAll('.validate-select');
                var secAllValidated = secSelects.length > 0, secFailed = false;
                secSelects.forEach(function(s) {
                    if (s.value !== 'validated') secAllValidated = false;
                    if (s.value === 'failed') secFailed = true;
                });
                var summary = sec.querySelector('summary');
                if (summary) {
                    summary.classList.toggle('section-ok', secSelects.length === 0 || secAllValidated);
                    summary.classList.toggle('section-failed', secFailed);
                }
            });

            var fullyValidated = (qTotal === 0) || (qValidated === qTotal);
            var hasFailures = qFailed > 0;
            var summaryRow = document.getElementById('summary-row-' + idx);
            if (summaryRow) {
                summaryRow.classList.toggle('query-validated', fullyValidated);
                summaryRow.classList.toggle('query-has-failures', hasFailures);
            }
            var reviewedCell = document.getElementById('reviewed-' + idx);
            if (reviewedCell) {
                reviewedCell.textContent = qValidated + ' / ' + qTotal + (qFailed ? ' (' + qFailed + ' failed)' : '');
                reviewedCell.classList.toggle('validation-ok', fullyValidated);
                reviewedCell.classList.toggle('validation-issue', hasFailures);
            }

            // Validation column: only overwrite it when no automatic expectations/changed-rows check ran for
            // this query -- that check is an independent signal from manual review and always wins otherwise.
            var validationCell = document.getElementById('validation-' + idx);
            if (validationCell && validationCell.getAttribute('data-auto-checked') === '0') {
                if (qTotal > 0 && qPending === 0 && qFailed > 0) {
                    validationCell.textContent = 'Check Complete — ' + qFailed + ' Failed';
                    validationCell.className = 'validation-issue';
                } else if (qTotal > 0 && qPending === 0) {
                    validationCell.textContent = 'Check Complete';
                    validationCell.className = 'validation-ok';
                } else if (qFailed > 0) {
                    validationCell.textContent = qFailed + ' Failed, ' + qPending + ' Pending';
                    validationCell.className = 'validation-issue';
                } else {
                    validationCell.textContent = 'Not checked';
                    validationCell.className = 'validation-none';
                }
            }
        });

        var banner = document.getElementById('overall-banner');
        if (banner) {
            if (totalItems === 0) {
                banner.textContent = 'Overall status: no differences found -- nothing to validate.';
                banner.className = 'banner banner-ok';
            } else if (totalFailed > 0) {
                banner.textContent = 'Overall status: ' + totalFailed + ' item(s) failed validation -- ' +
                    totalValidated + ' / ' + totalItems + ' validated.';
                banner.className = 'banner banner-issue';
            } else if (totalValidated === totalItems) {
                banner.textContent = 'Overall status: all ' + totalItems + ' difference(s) manually validated.';
                banner.className = 'banner banner-ok';
            } else {
                banner.textContent = 'Overall status: ' + totalValidated + ' / ' + totalItems +
                    ' difference(s) validated -- ' + (totalItems - totalValidated) + ' still pending review.';
                banner.className = 'banner banner-pending';
            }
        }
    }

    function onValidateChange(select) {
        select.classList.remove('select-pending', 'select-validated', 'select-failed');
        select.classList.add('select-' + select.value);
        computeRollups();
    }

    function toggleSelectAll(headerCb) {
        // The little checkbox in a single table's header row: selects/clears just that table.
        var table = headerCb.closest('table');
        if (!table) return;
        table.querySelectorAll('.row-select').forEach(function(cb) { cb.checked = headerCb.checked; });
    }

    function bulkSelectAll(containerId, checked) {
        var root = containerId ? document.getElementById(containerId) : document;
        if (!root) return;
        root.querySelectorAll('.row-select').forEach(function(cb) { cb.checked = checked; });
        root.querySelectorAll('.select-all-check').forEach(function(h) { h.checked = checked; });
    }

    function bulkSetSelected(containerId, status) {
        // Acts only on rows whose Select checkbox is checked -- never touches an unselected row's status, so
        // Validate/Fail/Reset can be applied to the same selection in any order with no need to undo first.
        var root = containerId ? document.getElementById(containerId) : document;
        if (!root) return;
        var changed = 0;
        root.querySelectorAll('.row-select:checked').forEach(function(cb) {
            var tr = cb.closest('tr');
            var sel = tr && tr.querySelector('.validate-select');
            if (!sel || sel.disabled) return;
            sel.value = status;
            sel.classList.remove('select-pending', 'select-validated', 'select-failed');
            sel.classList.add('select-' + status);
            changed++;
        });
        if (changed) {
            computeRollups();
        } else {
            alert('No rows selected in this scope -- check the row(s) you want to update first (or use "Select all").');
        }
    }

    function exportValidation() {
        var validated = [], failed = [];
        document.querySelectorAll('.validate-select').forEach(function(s) {
            if (s.value === 'validated') validated.push(s.getAttribute('data-id'));
            else if (s.value === 'failed') failed.push(s.getAttribute('data-id'));
        });
        var blob = new Blob([JSON.stringify({validated_ids: validated, failed_ids: failed}, null, 2)],
                             {type: 'application/json'});
        var a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = 'validated.json';
        document.body.appendChild(a);
        a.click();
        document.body.removeChild(a);
        URL.revokeObjectURL(a.href);
    }

    function importValidation(input) {
        var file = input.files && input.files[0];
        if (!file) return;
        var reader = new FileReader();
        reader.onload = function(e) {
            try {
                var data = JSON.parse(e.target.result);
                var validated = new Set(data.validated_ids || []);
                var failed = new Set(data.failed_ids || []);
                document.querySelectorAll('.validate-select').forEach(function(s) {
                    var id = s.getAttribute('data-id');
                    var status = failed.has(id) ? 'failed' : (validated.has(id) ? 'validated' : 'pending');
                    s.value = status;
                    s.classList.remove('select-pending', 'select-validated', 'select-failed');
                    s.classList.add('select-' + status);
                });
                computeRollups();
            } catch (err) {
                alert('Could not read validation file: ' + err);
            }
        };
        reader.readAsText(file);
        input.value = '';
    }

    function sortTableBy(table, colIndex, header) {
        var headerRow = (table.tHead && table.tHead.rows[0]) || table.rows[0];
        var tbody = table.tBodies && table.tBodies[0];
        var dataRows, parent;
        if (tbody && tbody !== headerRow.parentNode) {
            // Explicit <thead>/<tbody> (e.g. a pandas-rendered table) -- header and data live in separate parents.
            dataRows = Array.prototype.slice.call(tbody.rows);
            parent = tbody;
        } else {
            // No explicit <thead>: the header is just this table's first row, data rows follow it in the same
            // (possibly browser-inserted implicit) <tbody> -- slice it off so it doesn't get sorted into the data.
            dataRows = Array.prototype.slice.call(table.rows).slice(1);
            parent = headerRow.parentNode;
        }

        var ascending = header.getAttribute('data-sort-dir') !== 'asc';
        Array.prototype.forEach.call(headerRow.cells, function(th) {
            th.removeAttribute('data-sort-dir');
            th.classList.remove('sorted-asc', 'sorted-desc');
        });
        header.setAttribute('data-sort-dir', ascending ? 'asc' : 'desc');
        header.classList.add(ascending ? 'sorted-asc' : 'sorted-desc');

        function cellValue(row) {
            var cell = row.cells[colIndex];
            if (!cell) return '';
            var control = cell.querySelector('select, input');
            if (control) return control.tagName === 'SELECT' ? control.value : (control.checked ? '1' : '0');
            return cell.textContent.trim();
        }
        dataRows.sort(function(a, b) {
            var av = cellValue(a), bv = cellValue(b);
            var an = parseFloat(av), bn = parseFloat(bv);
            var cmp = (av !== '' && bv !== '' && !isNaN(an) && !isNaN(bn))
                ? an - bn
                : av.localeCompare(bv, undefined, {numeric: true, sensitivity: 'base'});
            return ascending ? cmp : -cmp;
        });
        dataRows.forEach(function(row) { parent.appendChild(row); });
    }

    function initSortableTables() {
        // Click any column header to sort that table by it (click again to reverse) -- every table in the
        // report gets this: summary tables and each query's Added/Updated/Deleted tables. Sorting only
        // reorders existing <tr> elements, so Select/Reviewed controls and their data stay fully intact and
        // the bulk toolbars keep working exactly the same afterward, regardless of row order.
        document.querySelectorAll('table').forEach(function(table) {
            var headerRow = (table.tHead && table.tHead.rows[0]) || table.rows[0];
            if (!headerRow) return;
            Array.prototype.forEach.call(headerRow.cells, function(th, idx) {
                if (th.tagName !== 'TH') return;
                if (th.querySelector('input, select')) return;  // skip the Select-all checkbox header
                th.classList.add('sortable-th');
                th.addEventListener('click', function(e) {
                    e.stopPropagation();
                    sortTableBy(table, idx, th);
                });
            });
        });
    }

    window.addEventListener('DOMContentLoaded', function() {
        computeRollups();
        initSortableTables();
    });
    </script>
    """

    banner_text, banner_cls = _overall_banner(validation_summary)
    total_diff_items = validation_summary.get("total_items", 0) if validation_summary else 0
    html_parts = [
        "<html><head><meta charset='utf-8'>", css, js, "</head><body>",
        f"<h1>SQL Server {prod_label} vs {ppe_label} Comparison Report</h1>",
        f"<div id='overall-banner' class='banner {banner_cls}'>{html.escape(banner_text)}</div>",
        (
            "<div class='toolbar'><span class='locked-note'>Read-only shareable copy -- validation is locked. "
            f"Generated {dt.datetime.now().strftime('%Y-%m-%d %H:%M')}.</span></div>"
            if locked else
            "<div class='toolbar'>"
            "<button onclick='exportValidation()'>Save validation</button>"
            "<button onclick=\"document.getElementById('importFile').click()\">Load validation</button>"
            "<input type='file' id='importFile' accept='.json' style='display:none' onchange='importValidation(this)'>"
            "</div>"
            + (_bulk_toolbar_html(None, label="Bulk (entire report):") if total_diff_items > 0 else "")
        ),
        f"<p class='meta'>Generated: {dt.datetime.now().isoformat(timespec='seconds')}<br>"
        f"<strong>Added</strong> = in {ppe_label}, not in {prod_label}. "
        f"<strong>Updated</strong> = value changed (old value struck through → new value). "
        f"<strong>Deleted</strong> = in {prod_label}, not in {ppe_label}. "
        + (
            "This copy is locked for sharing -- each row's Reviewed status reflects the validation state at bake "
            "time and can't be changed here.</p>"
            if locked else
            "Click a row below to expand its details. Set <strong>Reviewed</strong> next to a row to Validated "
            "once you've manually confirmed it, or Failed if it's wrong -- sections, queries, and the banner "
            "above turn green once every item is Validated (red if any is Failed). Use Save/Load validation to "
            "persist your progress across report re-runs.</p>"
        ),
    ]

    if changed_rows_summary:
        cr = changed_rows_summary
        html_parts.append(
            f"<p class='meta'><strong>Changed-rows coverage</strong> "
            f"({html.escape(cr['source'])}, {html.escape(cr['env'])}): {cr['matched']} of {cr['total']} "
            "claimed change(s) observed in at least one query's diff below.</p>"
        )
        if not cr["unmatched_df"].empty:
            html_parts.append(
                f"<details><summary>Claimed changes never observed in any query's diff "
                f"({len(cr['unmatched_df'])}) — may mean the deployment didn't take effect, or none of these "
                "queries cover that data</summary>"
            )
            html_parts.append(cr["unmatched_df"].to_html(index=False, escape=True))
            html_parts.append("</details>")

    # Group by category (the query's immediate subfolder under queries_dir, set in main()) so related queries
    # share one table, and so a row's detail block renders right after ITS OWN table -- not after every table
    # in the report. Results already arrive pre-grouped by category (discover_query_files groups queries before
    # main()'s loop runs them), so a simple first-seen grouping here reconstructs contiguous category blocks.
    categories: dict[str, list[int]] = {}
    for i, r in enumerate(results):
        categories.setdefault(r.get("category", ""), []).append(i)
    multi_category = len(categories) > 1

    summary_header = (
        "<tr><th>Query</th><th>Status</th><th>Mode</th><th>Key Columns</th>"
        f"<th>{prod_label} Rows</th><th>{ppe_label} Rows</th><th>Added</th><th>Updated</th><th>Deleted</th>"
        "<th>Validation</th><th class='reviewed-col'>Reviewed</th><th>Error</th></tr>"
    )

    for category, indices in categories.items():
        if multi_category:
            heading = category or "Uncategorized"
            html_parts.append(f"<h2 class='category-heading'>{html.escape(heading)}</h2>")
        html_parts.append(f"<table class='summary-table'>{summary_header}")

        for i in indices:
            r = results[i]
            detail_id = f"detail-{i}"
            if r.get("status") == "ERROR":
                html_parts.append(
                    f"<tr class='row-ERROR'><td>{html.escape(r['name'])}</td><td class='status-ERROR'>ERROR</td>"
                    f"<td colspan='9'></td><td>{html.escape(r.get('error',''))}</td></tr>"
                )
                continue
            status = r["status"]
            auto_checked = r.get("validation_checked", False)
            reviewed_n = r.get("query_validated_item_count", 0)
            reviewed_total = r.get("query_diff_item_count", 0)
            failed_n = r.get("query_failed_item_count", 0)
            pending_n = reviewed_total - reviewed_n - failed_n
            if auto_checked:
                # Automatic Expected/Unexpected classification (expectations.json / changed-rows table) ran for
                # this query -- that's an independent signal from manual review, so its text always wins here.
                vstatus = r.get("validation_status", "Not checked")
                vclass = "validation-ok" if vstatus == "All validated" else "validation-issue"
            elif reviewed_total > 0 and pending_n == 0 and failed_n > 0:
                vstatus = f"Check Complete — {failed_n} Failed"
                vclass = "validation-issue"
            elif reviewed_total > 0 and pending_n == 0:
                # No automatic check configured, but every diff item has been manually reviewed -- "Not checked"
                # would wrongly read as "nobody looked at this", so say so explicitly instead.
                vstatus = "Check Complete"
                vclass = "validation-ok"
            elif failed_n > 0:
                vstatus = f"{failed_n} Failed, {pending_n} Pending"
                vclass = "validation-issue"
            else:
                vstatus = "Not checked"
                vclass = "validation-none"
            row_cls = f"summary-row row-{status}"
            if reviewed_total > 0:
                row_cls += " has-diffs"
            if r.get("query_fully_validated"):
                row_cls += " query-validated"
            if r.get("query_has_failures"):
                row_cls += " query-has-failures"
            reviewed_text = f"{reviewed_n} / {reviewed_total}" + (f" ({failed_n} failed)" if failed_n else "")
            html_parts.append(
                f"<tr id='summary-row-{i}' class='{row_cls}' onclick=\"toggleDetail('{detail_id}')\">"
                f"<td>{html.escape(r['name'])}</td><td class='status-{status}'><span class='status-text'>{status}</span></td>"
                f"<td>{r['mode']}</td><td>{html.escape(', '.join(r.get('key_columns') or []) or '(none)')}</td>"
                f"<td>{r['prod_row_count']}</td><td>{r['ppe_row_count']}</td>"
                f"<td>{r['added_count']}</td><td>{r['updated_count']}</td><td>{r['deleted_count']}</td>"
                f"<td id='validation-{i}' class='{vclass}' data-auto-checked='{1 if auto_checked else 0}'>"
                f"{html.escape(vstatus)}</td>"
                f"<td id='reviewed-{i}'>{html.escape(reviewed_text)}</td><td></td></tr>"
            )
        html_parts.append("</table>")

        for i in indices:
            r = results[i]
            if r.get("status") == "ERROR":
                continue
            detail_id = f"detail-{i}"
            id_columns = _local_columns_for_mapping(r)
            sv = r.get("section_status", {})
            html_parts.append(
                f"<div id='{detail_id}' class='detail-block' data-index='{i}' "
                f"data-query='{html.escape(r['name'])}' style='display:none'>"
            )
            html_parts.append(f"<h2>{html.escape(r['name'])}</h2>")
            html_parts.append(
                f"<p class='meta'>{prod_label} rows: {r['prod_row_count']} &nbsp;|&nbsp; "
                f"{ppe_label} rows: {r['ppe_row_count']} &nbsp;|&nbsp; Mode: {r['mode']} &nbsp;|&nbsp; "
                f"Status: <span class='status-{r['status']}'>{r['status']}</span></p>"
            )
            if r.get("params"):
                html_parts.append(f"<p class='meta'>Parameters: <strong>{html.escape(_param_label(r['params']))}</strong></p>")
            if r.get("sql"):
                html_parts.append(
                    "<details class='sql-details'><summary>Query"
                    + (" (as run, with parameters substituted)" if r.get("params") else "")
                    + f"</summary><pre class='sql-block'>{html.escape(r['sql'])}</pre></details>"
                )
            if not r["schema_match"]:
                html_parts.append(
                    f"<p><strong>Schema mismatch.</strong> "
                    f"{prod_label}-only columns: {html.escape(', '.join(r['prod_only_columns']) or '(none)')} &nbsp;|&nbsp; "
                    f"{ppe_label}-only columns: {html.escape(', '.join(r['ppe_only_columns']) or '(none)')}</p>"
                )
            if r.get("validation_checked"):
                vstatus2 = r.get("validation_status", "Not checked")
                vclass2 = ("validation-ok" if vstatus2 == "All validated"
                           else "validation-none" if vstatus2 == "Not checked" else "validation-issue")
                html_parts.append(f"<p class='meta'>Validation: <span class='{vclass2}'>{html.escape(vstatus2)}</span> "
                                   "— rows/cells below are tagged Expected (green) or Unexpected (red); "
                                   "hover a changed cell for the reason.</p>")

            if not locked and r.get("query_diff_item_count", 0) > 0:
                html_parts.append(_bulk_toolbar_html(detail_id, "bulk-toolbar-query", "Bulk (this query):"))

            def section_cls(name):
                s = sv.get(name)
                if s == "validated":
                    return "section-details section-ok"
                if s == "failed":
                    return "section-details section-failed"
                return "section-details"

            html_parts.append(f"<details id='details-{i}-added' class='{section_cls('added')}' data-section='added'>"
                               f"<summary>Added ({r['added_count']}) "
                               f"— in {ppe_label}, not in {prod_label}</summary>")
            if not locked and r.get("added_count", 0) > 0:
                html_parts.append(_bulk_toolbar_html(f"details-{i}-added", label="Bulk (this section):"))
            html_parts.append(_plain_table_html(r["added_rows"], r["name"], "added", id_columns, locked))
            html_parts.append("</details>")

            if r["mode"] == "keyed":
                html_parts.append(f"<details id='details-{i}-updated' class='{section_cls('updated')}' "
                                   f"data-section='updated'><summary>Updated ({r['updated_count']})</summary>")
                if not locked and r.get("updated_count", 0) > 0:
                    html_parts.append(_bulk_toolbar_html(f"details-{i}-updated", label="Bulk (this section):"))
                html_parts.append(_updated_table_html(r["updated_rows"], r["key_columns"], r["non_key_columns"],
                                                       r.get("updated_manual_status"), r["name"], id_columns, locked))
                html_parts.append("</details>")
            else:
                html_parts.append(
                    "<details><summary>Updated — N/A</summary>"
                    "<p class='meta'>No key specified for this query, so a changed value can't be distinguished "
                    "from an add+delete pair. Add a key (keys.json or --key) for precise Updated diffs.</p></details>"
                )

            html_parts.append(f"<details id='details-{i}-deleted' class='{section_cls('deleted')}' "
                               f"data-section='deleted'><summary>Deleted ({r['deleted_count']}) "
                               f"— in {prod_label}, not in {ppe_label}</summary>")
            if not locked and r.get("deleted_count", 0) > 0:
                html_parts.append(_bulk_toolbar_html(f"details-{i}-deleted", label="Bulk (this section):"))
            html_parts.append(_plain_table_html(r["deleted_rows"], r["name"], "deleted", id_columns, locked))
            html_parts.append("</details>")

            if r["mode"] == "keyed" and not r["duplicate_keys"].empty:
                html_parts.append("<details><summary>Non-unique keys "
                                   f"({len(r['duplicate_keys'])}) — row counts per side; "
                                   "extra rows are folded into Added/Deleted above</summary>")
                html_parts.append(r["duplicate_keys"].to_html(index=False, escape=True))
                html_parts.append("</details>")

            if r.get("missing_expectations"):
                html_parts.append(f"<details><summary>Missing expected changes "
                                   f"({len(r['missing_expectations'])}) — listed in the requirement but not "
                                   "observed in this diff</summary>")
                html_parts.append(_missing_expectations_html(r["missing_expectations"]))
                html_parts.append("</details>")

            html_parts.append("</div>")

    html_parts.append("</body></html>")
    output_path.write_text("\n".join(html_parts), encoding="utf-8")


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
    parser.add_argument("--expectations-file", default=None,
                         help="Path to a JSON file mapping query name -> list of expected changes to validate "
                              "Added/Updated/Deleted results against (default: expectations.json if it exists; "
                              "see expectations.example.json)")
    parser.add_argument("--changed-rows-file", default=None,
                         help="Path to a .sql file that returns the canonical list of rows a requirement actually "
                              "changed (default: changed_rows.sql if it exists). Run once, against --changed-rows-env. "
                              "Every query's Added/Updated/Deleted diff is cross-checked against this result.")
    parser.add_argument("--changed-rows-key", default=None,
                         help="Comma-separated key column name(s) AS THEY APPEAR in the changed-rows query result "
                              "that identify a changed entity, e.g. --changed-rows-key CustomerId. Required if "
                              "--changed-rows-file is used (or defaulted).")
    parser.add_argument("--changed-rows-env", choices=["prod", "ppe"], default="ppe",
                         help="Which environment to run the changed-rows query against (default: ppe)")
    parser.add_argument("--changed-rows-reason-column", default=None,
                         help="Optional column in the changed-rows query result whose value is shown as the "
                              "'reason' for an Expected tag (e.g. a ticket ID or change-type column)")
    parser.add_argument("--changed-rows-map", action="append", default=None,
                         help="Mapping from this query's column(s) to the changed-rows table's column(s) when "
                              "names differ, e.g. --changed-rows-map OrderId=SourceOrderId. May be repeated or "
                              "comma-separated. Only valid together with --file; overrides any changed_rows_map "
                              "in --keys-file for this query. If omitted, columns with identical names in both "
                              "are auto-matched.")
    parser.add_argument("--validated-file", default=None,
                         help="Path to a validated.json file (as exported by the HTML report's 'Save validation' "
                              "button) listing diff rows a human has already manually reviewed: {\"validated_ids\": "
                              "[...], \"failed_ids\": [...]}. Those rows are pre-set to Validated/Failed in this "
                              "run's reports; anything absent from both lists is Pending. Default: validated.json "
                              "if it exists.")
    parser.add_argument("--finalize", action="store_true",
                         help="Also write a locked, read-only '_final.html' copy of the HTML report -- Reviewed "
                              "dropdowns disabled and the Save/Load validation toolbar removed -- suitable for "
                              "sharing outside the validation loop (e.g. with the rest of the org). Bakes in "
                              "whatever validation state --validated-file (or validated.json) provides.")
    parser.add_argument("--params-file", default=None,
                         help="Path to a JSON file mapping query name -> list of parameter-set objects to "
                              "substitute into that query's {{Placeholder}} tokens, e.g. "
                              "{\"orders_by_day\": [{\"RegionId\": 1}, {\"RegionId\": 2}]}. Each set produces its "
                              "own separately-run, separately-reported result. A query not listed runs once, "
                              "unsubstituted. Default: params.json if it exists.")
    parser.add_argument("--param", action="append", default=None,
                         help="Parameter NAME=VALUE for this query's {{NAME}} placeholder(s), e.g. "
                              "--param RegionId=5. May be repeated or comma-separated. Only valid together with "
                              "--file; overrides any --params-file entries for this query, running it once with "
                              "just these values instead of once per params.json entry.")
    args = parser.parse_args()

    if args.key and not args.file:
        parser.error("--key requires --file (a key applies to one query); "
                     "use --keys-file to set keys for multiple queries at once.")
    if args.changed_rows_map and not args.file:
        parser.error("--changed-rows-map requires --file (it applies to one query); "
                     "use changed_rows_map entries in --keys-file for multiple queries at once.")
    if args.param and not args.file:
        parser.error("--param requires --file (params apply to one query); "
                     "use --params-file to set parameter sets for multiple queries at once.")

    config_path = Path(args.config)
    if not config_path.exists():
        print(f"Config file not found: {config_path}", file=sys.stderr)
        sys.exit(1)
    config = json.loads(config_path.read_text(encoding="utf-8"))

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

    if args.expectations_file:
        exp_path = Path(args.expectations_file)
        if not exp_path.exists():
            print(f"Expectations file not found: {exp_path}", file=sys.stderr)
            sys.exit(1)
        expectations_config = load_expectations(exp_path)
    else:
        default_exp_file = Path("expectations.json")
        expectations_config = load_expectations(default_exp_file) if default_exp_file.exists() else {}

    # Changed-rows table: the canonical list of rows a requirement actually
    # changed. Loaded once, up front, then cross-checked against every
    # query's diff below.
    changed_rows_df = None
    changed_rows_key = None
    changed_rows_source_name = None
    changed_rows_env_label = None
    changed_rows_matched_tracker: set = set()

    cr_path_arg = args.changed_rows_file
    default_cr_path = Path("changed_rows.sql")
    cr_path = Path(cr_path_arg) if cr_path_arg else (default_cr_path if default_cr_path.exists() else None)
    if cr_path:
        if not cr_path.exists():
            print(f"Changed-rows file not found: {cr_path}", file=sys.stderr)
            sys.exit(1)
        if not args.changed_rows_key:
            print("--changed-rows-key is required when using a changed-rows file "
                  f"(list the key column(s) as they appear in {cr_path}'s result, e.g. --changed-rows-key CustomerId)",
                  file=sys.stderr)
            sys.exit(1)
        changed_rows_key = [c.strip() for c in args.changed_rows_key.split(",") if c.strip()]
        changed_rows_env_label = ppe_label if args.changed_rows_env == "ppe" else prod_label
        cr_conn_str = ppe_conn_str if args.changed_rows_env == "ppe" else prod_conn_str
        cr_sql = cr_path.read_text(encoding="utf-8")
        print(f"Loading changed-rows table from {cr_path.name} (against {changed_rows_env_label})...")
        try:
            changed_rows_df = run_query(cr_conn_str, cr_sql)
        except Exception as e:
            print(f"Changed-rows query failed: {e}", file=sys.stderr)
            sys.exit(1)
        missing_cr_cols = [c for c in changed_rows_key if c not in changed_rows_df.columns]
        if missing_cr_cols:
            print(f"Changed-rows key column(s) {missing_cr_cols} not found in the changed-rows query result. "
                  f"Columns are: {list(changed_rows_df.columns)}", file=sys.stderr)
            sys.exit(1)
        changed_rows_source_name = cr_path.name
        print(f"  -> {len(changed_rows_df)} row(s)")

    cli_changed_rows_map = parse_changed_rows_map_arg(args.changed_rows_map)

    if args.params_file:
        params_file_path = Path(args.params_file)
        if not params_file_path.exists():
            print(f"Params file not found: {params_file_path}", file=sys.stderr)
            sys.exit(1)
        params_config = load_params_config(params_file_path)
    else:
        default_params_file = Path("params.json")
        params_config = load_params_config(default_params_file) if default_params_file.exists() else {}

    cli_param_override = parse_param_arg(args.param)

    if args.validated_file:
        validated_path = Path(args.validated_file)
        if not validated_path.exists():
            print(f"Validated-file not found: {validated_path}", file=sys.stderr)
            sys.exit(1)
        manual_review = load_validated(validated_path)
    else:
        default_validated_file = Path("validated.json")
        manual_review = (load_validated(default_validated_file) if default_validated_file.exists()
                          else {"validated": set(), "failed": set()})
    if manual_review["validated"] or manual_review["failed"]:
        print(f"Loaded {len(manual_review['validated'])} previously-validated and "
              f"{len(manual_review['failed'])} previously-failed item(s)")

    queries_dir = Path(args.queries_dir)
    query_files = discover_query_files(queries_dir, args.file)
    if not query_files:
        print(f"No .sql files found in {queries_dir}", file=sys.stderr)
        sys.exit(1)

    print(f"Running {len(query_files)} quer{'y' if len(query_files)==1 else 'ies'} against {prod_label} and {ppe_label}...")

    results = []
    for category, path in query_files:
        query_cfg = keys_config.get(path.stem, {})
        key_columns = cli_key_columns if (args.file and cli_key_columns) else query_cfg.get("key")
        changed_rows_map = cli_changed_rows_map if (args.file and cli_changed_rows_map) else query_cfg.get("changed_rows_map")
        expectations = expectations_config.get(path.stem)

        param_sets = [cli_param_override] if (args.file and cli_param_override) else params_config.get(path.stem)
        if not param_sets:
            param_sets = [None]  # unparameterized: single run, same as before

        for params in param_sets:
            display_name = f"{path.stem} [{_param_label(params)}]" if params else path.stem
            label = f" (key: {', '.join(key_columns)})" if key_columns else ""
            label += f" (checking {len(expectations)} expectation(s))" if expectations else ""
            label += " (checking changed-rows table)" if changed_rows_df is not None else ""
            label += f" (params: {_param_label(params)})" if params else ""
            label += f" [{category}]" if category else ""
            print(f"  - {display_name}{label}")
            try:
                entry = process_query_file(path, prod_conn_str, ppe_conn_str, key_columns, expectations,
                                            changed_rows_df, changed_rows_map, args.changed_rows_reason_column,
                                            changed_rows_matched_tracker, manual_review, params, display_name)
            except Exception:
                entry = {"name": display_name, "file": str(path), "status": "ERROR", "error": traceback.format_exc()}
            entry["category"] = category
            results.append(entry)
            print(f"    -> {entry.get('status')}")

    changed_rows_summary = None
    if changed_rows_df is not None:
        unmatched_df = (changed_rows_df.drop(index=sorted(changed_rows_matched_tracker))
                         if changed_rows_matched_tracker else changed_rows_df.copy())
        changed_rows_summary = {
            "total": len(changed_rows_df),
            "matched": len(changed_rows_matched_tracker),
            "unmatched_df": unmatched_df.reset_index(drop=True),
            "source": changed_rows_source_name,
            "env": changed_rows_env_label,
        }
        print(f"Changed-rows coverage: {changed_rows_summary['matched']} of {changed_rows_summary['total']} "
              "claimed change(s) observed in at least one query's diff")

    ok_results = [r for r in results if r.get("status") != "ERROR"]
    total_diff_items = sum(r.get("query_diff_item_count", 0) for r in ok_results)
    total_validated_items = sum(r.get("query_validated_item_count", 0) for r in ok_results)
    total_failed_items = sum(r.get("query_failed_item_count", 0) for r in ok_results)
    validation_summary = {
        "total_items": total_diff_items,
        "validated_items": total_validated_items,
        "failed_items": total_failed_items,
        "fully_validated": total_diff_items > 0 and total_validated_items == total_diff_items,
    }
    if total_diff_items:
        print(f"Manual validation: {total_validated_items} of {total_diff_items} diff item(s) validated"
              + (f", {total_failed_items} failed" if total_failed_items else ""))

    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")

    if args.format in ("excel", "both"):
        xlsx_path = output_dir / f"comparison_report_{timestamp}.xlsx"
        generate_excel_report(results, xlsx_path, prod_label, ppe_label, changed_rows_summary, validation_summary)
        print(f"Excel report: {xlsx_path}")

    if args.format in ("html", "both"):
        html_path = output_dir / f"comparison_report_{timestamp}.html"
        generate_html_report(results, html_path, prod_label, ppe_label, changed_rows_summary, validation_summary)
        print(f"HTML report: {html_path}")

        if args.finalize:
            final_path = output_dir / f"comparison_report_{timestamp}_final.html"
            generate_html_report(results, final_path, prod_label, ppe_label, changed_rows_summary,
                                  validation_summary, locked=True)
            print(f"Final shareable report (read-only): {final_path}")

    mismatches = [r for r in results if r.get("status") == "MISMATCH"]
    errors = [r for r in results if r.get("status") == "ERROR"]
    if errors or mismatches:
        sys.exit(2)


if __name__ == "__main__":
    main()
