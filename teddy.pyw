"""Teddy - a friendly dark-mode table profiler for Teradata.

Install (once):  py -m pip install teradatasql
Run:             double-click this file, or  py teddy.pyw
(tkinter, which draws the window, is included with the standard Windows Python installer.)

How it works:
  1. Connect with your Teradata server, username and password.
  2. Type the table as DATABASE.TABLE and click "Load columns".
  3. Select the columns that only need a NULL + negative-value check (IDs etc.).
     All other columns get the full distinct-value profile (NULL counted as a value).
  4. Click "Start profiling". The CSV is saved to your Downloads folder.
"""

from __future__ import annotations

import csv
import json
import os
import queue
import re
import subprocess
import sys
import threading
import tkinter as tk
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from tkinter import messagebox, ttk
from typing import Any

try:
    import teradatasql
except ImportError:  # reported in a friendly dialog by main()
    teradatasql = None

# ----------------------------------------------------------------------------
# SET ONCE
# ----------------------------------------------------------------------------
TERADATA_HOST = "YOUR_TERADATA_HOSTNAME"   # e.g. "server.company.com" (pre-fills the Server box)
LOGMECH = ""                               # "", "LDAP", "KRB5" or "TD2" (pre-selects the Logon method)
WARN_DISTINCT_THRESHOLD = 100_000          # warn when a column has more distinct values than this
LARGE_TABLE_ROWS = 50_000_000              # ask for confirmation before profiling tables bigger than this
TOP_N_VALUES = 30                          # size of the "top N" option
MAX_NEGATIVE_VALUES_LISTED = 10_000        # distinct negative values listed per column
# ----------------------------------------------------------------------------

EXCEL_MAX_DATA_ROWS = 1_048_575            # Excel's row limit (1,048,576) minus the header row
LOCK = "LOCKING ROW FOR ACCESS "           # read without blocking/being blocked by writers
FETCH_SIZE = 10_000
IDENTIFIER_RE = re.compile(r"^[A-Za-z_][A-Za-z0-9_$]*$")

# Types that cannot be grouped. Anything else is attempted; if Teradata rejects
# a column, it is recorded as ERROR in the CSV and the run continues.
NON_GROUPABLE_CODES = {"BO", "CO", "JN", "XM", "A1", "AN", "UT", "DT"}
CHAR_CODES = {"CV", "CF"}
NUMERIC_CODES = {"I1", "I2", "I", "I8", "D", "N", "F"}

TYPE_NAMES = {
    "I1": "BYTEINT", "I2": "SMALLINT", "I": "INTEGER", "I8": "BIGINT",
    "D": "DECIMAL", "N": "NUMBER", "F": "FLOAT", "DA": "DATE", "AT": "TIME",
    "TS": "TIMESTAMP", "TZ": "TIME WITH TIME ZONE", "SZ": "TIMESTAMP WITH TIME ZONE",
    "CF": "CHAR", "CV": "VARCHAR", "BF": "BYTE", "BV": "VARBYTE", "BO": "BLOB",
    "CO": "CLOB", "JN": "JSON", "XM": "XML", "UT": "UDT", "A1": "ARRAY", "AN": "ARRAY",
}

FIELDNAMES = ["database_name", "table_name", "column_position", "column_name",
              "data_type", "check_type", "value", "is_null", "value_count",
              "total_rows", "value_percentage", "distinct_values_count", "note"]


# =========================================================================== #
# Profiling core (same logic as the command-line version)
# =========================================================================== #
class Cancelled(Exception):
    """Raised inside the worker when the user presses Stop."""


def quote_user_identifier(name: str) -> str:
    if not IDENTIFIER_RE.fullmatch(name):
        raise ValueError(
            f"Unsupported name {name!r}: use letters, digits, _ or $ only "
            "(first character a letter or _)."
        )
    return f'"{name}"'


def quote_catalog_identifier(name: str) -> str:
    return '"' + name.replace('"', '""') + '"'


def clean_table_input(raw: str) -> tuple[str, str]:
    """Tolerate pasted input like ' "Dashboard"."Sales_Revenue"; ' or '[dashboard].[sales_revenue]'."""
    text = raw.strip().rstrip(";").strip()
    for ch in ('"', "'", "`", "[", "]"):
        text = text.replace(ch, "")
    parts = [p.strip() for p in text.split(".")]
    if len(parts) != 2 or not all(parts):
        raise ValueError("Enter the table as DATABASE.TABLE, for example dashboard.sales_revenue")
    quote_user_identifier(parts[0])
    quote_user_identifier(parts[1])
    return parts[0], parts[1]


def get_downloads_dir() -> Path:
    if sys.platform == "win32":
        try:
            import winreg
            with winreg.OpenKey(
                winreg.HKEY_CURRENT_USER,
                r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders",
            ) as key:
                value, _ = winreg.QueryValueEx(key, "{374DE290-123F-4565-9164-39C4925E467B}")
            path = Path(os.path.expandvars(value))
            if path.is_dir():
                return path
        except OSError:
            pass
    return Path.home() / "Downloads"


def value_to_csv(value: Any) -> str:
    if value is None:
        return "NULL"
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, (date, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return format(value, "f")
    if isinstance(value, (bytes, bytearray)):
        return "0x" + bytes(value).hex()
    text = str(value)
    # Stop Excel from treating text as a formula (numbers are left alone).
    if isinstance(value, str) and text and text[0] in ("=", "+", "-", "@", "\t", "\r"):
        return "'" + text
    return text


def pct(count: int, total: int) -> str:
    return f"{(count / total * 100.0) if total else 0.0:.6f}"


def display_type(code: str) -> str:
    if not code:
        return "UNKNOWN"
    name = TYPE_NAMES.get(code)
    return f"{code} ({name})" if name else code


def short_error(exc: BaseException, limit: int = 300) -> str:
    return " ".join(str(exc).split())[:limit]


def get_columns(cursor, database: str, table: str) -> list[tuple[str, str]]:
    """Column names and type codes. ColumnsQV resolves types for views; falls back to ColumnsV."""
    for view in ("DBC.ColumnsQV", "DBC.ColumnsV"):
        try:
            cursor.execute(
                f"SELECT ColumnName, ColumnType FROM {view} "
                "WHERE DatabaseName = ? AND TableName = ? ORDER BY ColumnId",
                (database, table),
            )
            rows = cursor.fetchall()
        except teradatasql.Error:
            continue
        if rows:
            return [(str(r[0]).strip(), (str(r[1]).strip().upper() if r[1] is not None else ""))
                    for r in rows]
    return []


def fetch_distinct(cursor, qualified_table: str, col_name: str, quoted_col: str, type_code: str,
                   top_n: int, ui):
    """Return (kept, other_distinct, other_rows, distinct_total, grand_total, note).

    kept holds every distinct value (top_n == 0) or the top_n most frequent values plus
    the NULL group (top_n > 0); the remainder is summarized as other_distinct/other_rows.
    Text columns are grouped case-sensitively."""
    attempts = [True, False] if type_code in CHAR_CODES else [False]
    last_error: Exception | None = None
    for case_specific in attempts:
        expr = f"{quoted_col} (CASESPECIFIC)" if case_specific else quoted_col
        try:
            cursor.execute(
                f"{LOCK}SELECT {expr}, COUNT(*) FROM {qualified_table} GROUP BY 1 ORDER BY 2 DESC"
            )
            rows: list[tuple[Any, int]] = []
            total = distinct_total = non_null_kept = other_distinct = other_rows = 0
            warned = False
            while True:
                ui.check_stop()
                batch = cursor.fetchmany(FETCH_SIZE)
                if not batch:
                    break
                for value, count in batch:
                    c = int(count)
                    total += c
                    distinct_total += 1
                    if value is None or top_n == 0 or non_null_kept < top_n:
                        rows.append((value, c))
                        if value is not None:
                            non_null_kept += 1
                    else:
                        other_distinct += 1
                        other_rows += c
                if not warned and distinct_total > WARN_DISTINCT_THRESHOLD:
                    warned = True
                    ui.log(f"      WARNING: {col_name} has more than {WARN_DISTINCT_THRESHOLD:,} distinct "
                           "values so far. It may be an ID-like column; the CSV will be large. "
                           "Consider selecting it for the NULL + negative check next time.", "warn")
            note = ""
            if type_code in CHAR_CODES and not case_specific:
                note = "Grouped case-insensitively (case-sensitive grouping not accepted)."
            return rows, other_distinct, other_rows, distinct_total, total, note
        except teradatasql.Error as exc:
            last_error = exc
    assert last_error is not None
    raise last_error


def count_negatives(cursor, qualified_table: str, quoted_col: str) -> int:
    cursor.execute(f"{LOCK}SELECT COUNT(*) FROM {qualified_table} WHERE {quoted_col} < 0")
    return int(cursor.fetchone()[0])


def fetch_negative_values(cursor, qualified_table: str, quoted_col: str):
    """Return ([(value, count), ...], extra_distinct, extra_rows); most negative first, capped."""
    cursor.execute(
        f"{LOCK}SELECT {quoted_col}, COUNT(*) FROM {qualified_table} "
        f"WHERE {quoted_col} < 0 GROUP BY 1 ORDER BY 1"
    )
    rows: list[tuple[Any, int]] = []
    extra_distinct = extra_rows = 0
    while True:
        batch = cursor.fetchmany(FETCH_SIZE)
        if not batch:
            break
        for value, count in batch:
            if len(rows) < MAX_NEGATIVE_VALUES_LISTED:
                rows.append((value, int(count)))
            else:
                extra_distinct += 1
                extra_rows += int(count)
    return rows, extra_distinct, extra_rows


def make_row(database, table, position, column, dtype, check, total_rows, value="",
             is_null="", count="", percentage="", distinct_count="", note="") -> dict[str, Any]:
    return {"database_name": database, "table_name": table, "column_position": position,
            "column_name": column, "data_type": dtype, "check_type": check, "value": value,
            "is_null": is_null, "value_count": count, "total_rows": total_rows,
            "value_percentage": percentage, "distinct_values_count": distinct_count, "note": note}


def profile_table(cursor, database: str, table: str, columns: list[tuple[str, str]],
                  null_check: set[str], top_n: int, output_dir: Path, ui) -> Path | None:
    """Profile one table and return the CSV path (None if skipped or unreadable)."""
    qualified_table = f"{quote_user_identifier(database)}.{quote_user_identifier(table)}"
    n_cols = len(columns)

    # One scan: total rows + non-NULL counts + negative counts for the NULL-check columns.
    nc_list = [n for n, _ in columns if n in null_check]
    code_of = {n: c for n, c in columns}
    numeric_nc = [n for n in nc_list if code_of[n] in NUMERIC_CODES]
    parts = (["COUNT(*)"]
             + [f"COUNT({quote_catalog_identifier(n)})" for n in nc_list]
             + [f"SUM(CASE WHEN {quote_catalog_identifier(n)} < 0 THEN 1 ELSE 0 END)" for n in numeric_nc])
    ui.log("Counting rows...", "dim")
    try:
        cursor.execute(f"{LOCK}SELECT {', '.join(parts)} FROM {qualified_table}")
    except teradatasql.Error as exc:
        ui.log("Cannot read the table (missing SELECT access?): " + short_error(exc), "error")
        return None
    result = cursor.fetchone()
    total_rows = int(result[0])
    non_null = {n: int(result[i + 1]) for i, n in enumerate(nc_list)}
    neg_offset = 1 + len(nc_list)
    neg_rows = {n: int(result[neg_offset + j] or 0) for j, n in enumerate(numeric_nc)}
    ui.log(f"Table has {total_rows:,} rows and {n_cols} columns.", "info")

    full_scans = n_cols - len(null_check)
    if total_rows > LARGE_TABLE_ROWS and full_scans > 0:
        ui.log(f"WARNING: very large table ({total_rows:,} rows); {full_scans} full-table scans needed.", "warn")
        if not ui.confirm(
            f"This is a very large table ({total_rows:,} rows). Profiling will run {full_scans} "
            "full-table scans with grouping and sorting, which can be slow and may exceed your "
            "spool or CPU limits.\n\nTip: select more ID-like columns for the NULL + negative "
            "check to reduce the work.\n\nContinue anyway?"
        ):
            ui.log("Skipped this table.", "warn")
            return None

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe = lambda s: re.sub(r"[^A-Za-z0-9_-]+", "_", s)
    output_path = output_dir / f"profile_{safe(database)}_{safe(table)}_{stamp}.csv"
    tmp_path = output_path.with_name(output_path.name + ".tmp")

    written = 0
    warnings: list[str] = []
    excel_state = {"near": False, "over": False}
    try:
        with tmp_path.open("w", newline="", encoding="utf-8-sig") as f:
            writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
            writer.writeheader()

            def emit(r: dict[str, Any]) -> None:
                nonlocal written
                writer.writerow(r)
                written += 1

            for pos, (col, code) in enumerate(columns, start=1):
                ui.check_stop()
                dtype = display_type(code)
                tag = f"[{pos}/{n_cols}]"
                ui.progress(pos - 1, n_cols, f"Column {pos} of {n_cols}: {col}")

                if col in null_check:
                    nulls = total_rows - non_null[col]
                    ui.log(f"{tag} {col}: NULL check -> {nulls:,} NULLs ({pct(nulls, total_rows)}%)", "info")
                    emit(make_row(database, table, pos, col, dtype, "NULL_CHECK", total_rows,
                                  "NULL", "true", nulls, pct(nulls, total_rows)))

                    # ---- negative-value check (numeric columns only) ----
                    if code in NUMERIC_CODES or not code:
                        qcol = quote_catalog_identifier(col)
                        try:
                            if code in NUMERIC_CODES:
                                neg_count = neg_rows[col]
                            else:
                                neg_count = count_negatives(cursor, qualified_table, qcol)
                            neg_values, extra_distinct, extra_rows = [], 0, 0
                            if neg_count > 0:
                                neg_values, extra_distinct, extra_rows = fetch_negative_values(
                                    cursor, qualified_table, qcol)
                        except teradatasql.Error as exc:
                            msg = short_error(exc)
                            if not code:
                                ui.log("      negatives: could not check (column type unknown or not numeric)", "dim")
                                emit(make_row(database, table, pos, col, dtype, "NEGATIVE_CHECK",
                                              total_rows, note="Could not check: column type unknown or not numeric."))
                            else:
                                ui.log(f"      negatives: ERROR {msg}", "error")
                                warnings.append(f"{col}: negative-value check failed ({msg})")
                                emit(make_row(database, table, pos, col, dtype, "ERROR", total_rows,
                                              note=f"Negative-value check failed: {msg}"))
                            continue

                        distinct_neg = len(neg_values) + extra_distinct
                        if neg_count == 0:
                            ui.log("      negatives: none", "dim")
                            emit(make_row(database, table, pos, col, dtype, "NEGATIVE_CHECK", total_rows,
                                          "NEGATIVE_ROWS", "false", 0, pct(0, total_rows), 0,
                                          "No negative values found."))
                        else:
                            ui.log(f"      negatives: {neg_count:,} rows ({pct(neg_count, total_rows)}%), "
                                   f"{distinct_neg:,} distinct values", "warn")
                            note = "Percentages are of total table rows."
                            if extra_distinct:
                                note += (f" Only the first {len(neg_values):,} of {distinct_neg:,} distinct "
                                         "negative values are listed (most negative first).")
                                warnings.append(f"{col}: {distinct_neg:,} distinct negative values; "
                                                f"only {len(neg_values):,} listed")
                            emit(make_row(database, table, pos, col, dtype, "NEGATIVE_CHECK", total_rows,
                                          "NEGATIVE_ROWS", "false", neg_count, pct(neg_count, total_rows),
                                          distinct_neg, note))
                            for value, count in neg_values:
                                emit(make_row(database, table, pos, col, dtype, "NEGATIVE_VALUE", total_rows,
                                              value_to_csv(value), "false", count, pct(count, total_rows),
                                              distinct_neg))
                            if extra_distinct:
                                emit(make_row(database, table, pos, col, dtype, "NEGATIVE_VALUE", total_rows,
                                              f"({extra_distinct:,} more negative values not listed)", "false",
                                              extra_rows, pct(extra_rows, total_rows), distinct_neg))
                    else:
                        emit(make_row(database, table, pos, col, dtype, "NEGATIVE_CHECK", total_rows,
                                      note="Not applicable: non-numeric type."))
                    continue

                if code in NON_GROUPABLE_CODES:
                    ui.log(f"{tag} {col}: SKIPPED ({dtype} cannot be grouped)", "warn")
                    warnings.append(f"{col}: skipped, {dtype} cannot be grouped")
                    emit(make_row(database, table, pos, col, dtype, "SKIPPED", total_rows,
                                  note="Type cannot be grouped."))
                    continue

                ui.log(f"{tag} {col}: profiling distinct values...", "info")
                try:
                    values, other_distinct, other_rows, distinct, grand_total, note = fetch_distinct(
                        cursor, qualified_table, col, quote_catalog_identifier(col), code, top_n, ui)
                except teradatasql.Error as exc:
                    msg = short_error(exc)
                    ui.log(f"      ERROR: {msg}", "error")
                    warnings.append(f"{col}: failed ({msg})")
                    emit(make_row(database, table, pos, col, dtype, "ERROR", total_rows,
                                  note=f"Profiling failed: {msg}"))
                    continue

                if code == "F":
                    note = (note + " " if note else "") + "FLOAT is grouped on exact stored values."
                if distinct > WARN_DISTINCT_THRESHOLD:
                    note = (note + " " if note else "") + "High number of distinct values; column may be ID-like."
                    warnings.append(f"{col}: {distinct:,} distinct values (ID-like?)")

                projected = written + len(values) + (1 if other_distinct else 0)
                if projected > EXCEL_MAX_DATA_ROWS and not excel_state["over"]:
                    msg = (f"The CSV will exceed Excel's row limit ({EXCEL_MAX_DATA_ROWS:,}) while writing {col}. "
                           "Excel will silently cut off the rest when opening it; use a database "
                           "or Python/pandas to read it, or select ID-like columns for the NULL + negative check.")
                    ui.log(f"      WARNING: {msg}", "warn")
                    warnings.append(msg)
                    excel_state["over"] = True
                elif (projected > 0.8 * EXCEL_MAX_DATA_ROWS and not excel_state["near"]
                      and not excel_state["over"]):
                    msg = (f"The CSV is approaching Excel's row limit ({projected:,} of "
                           f"{EXCEL_MAX_DATA_ROWS:,} rows) at column {col}.")
                    ui.log(f"      WARNING: {msg}", "warn")
                    warnings.append(msg)
                    excel_state["near"] = True

                for value, count in values:
                    emit(make_row(database, table, pos, col, dtype, "DISTINCT_VALUES", total_rows,
                                  value_to_csv(value), "true" if value is None else "false",
                                  count, pct(count, grand_total), distinct, note))
                null_count = sum(c for v, c in values if v is None)
                ui.log(f"      {distinct:,} distinct values | NULLs: {null_count:,} "
                       f"({pct(null_count, grand_total)}%)", "dim")
                if other_distinct:
                    emit(make_row(database, table, pos, col, dtype, "OTHER_VALUES", total_rows,
                                  f"({other_distinct:,} other distinct values)", "false", other_rows,
                                  pct(other_rows, grand_total), distinct,
                                  f"Rolled up; only the top {top_n} values (plus NULL) are listed."))

                if grand_total != total_rows:
                    msg = (f"{col}: counts add up to {grand_total:,} but table had {total_rows:,} "
                           "rows (table changed while profiling)")
                    warnings.append(msg)
                    emit(make_row(database, table, pos, col, dtype, "VALIDATION_WARNING",
                                  total_rows, count=grand_total, note=msg))

        os.replace(tmp_path, output_path)  # no half-written report is ever left behind
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass

    ui.progress(n_cols, n_cols, "Finished")
    ui.log(f"Done. CSV saved to: {output_path}", "ok")
    ui.log(f"Rows written: {written:,}", "ok")
    if total_rows == 0:
        ui.log("Note: the table is empty; counts and percentages are zero.", "warn")
    if warnings:
        ui.log("Warnings (also in the CSV where applicable):", "warn")
        for w in warnings:
            ui.log(f"  - {w}", "warn")
    return output_path


# =========================================================================== #
# Background worker: owns the Teradata connection so the window never freezes
# =========================================================================== #
class UiBridge:
    """Lets the worker thread talk to the window without touching Tk directly."""

    def __init__(self, events: queue.Queue, stop_event: threading.Event):
        self.events = events
        self.stop_event = stop_event

    def log(self, text: str, level: str = "info") -> None:
        self.events.put(("log", text, level))

    def progress(self, done: int, total: int, text: str) -> None:
        self.events.put(("progress", done, total, text))

    def confirm(self, message: str) -> bool:
        reply: queue.Queue = queue.Queue()
        self.events.put(("confirm", message, reply))
        return bool(reply.get())

    def check_stop(self) -> None:
        if self.stop_event.is_set():
            raise Cancelled()


class DbWorker(threading.Thread):
    def __init__(self, events: queue.Queue, stop_event: threading.Event):
        super().__init__(daemon=True)
        self.events = events
        self.stop_event = stop_event
        self.tasks: queue.Queue = queue.Queue()
        self.conn = None
        self.cursor = None

    def run(self) -> None:
        while True:
            name, kwargs = self.tasks.get()
            if name == "quit":
                self._close()
                break
            try:
                getattr(self, "do_" + name)(**kwargs)
            except Cancelled:
                self.events.put(("cancelled",))
            except Exception as exc:  # report, keep the worker alive
                self.events.put(("task_error", name, f"{type(exc).__name__}: {short_error(exc, 400)}"))

    def _close(self) -> None:
        if self.conn is not None:
            try:
                self.conn.close()
            except Exception:
                pass
        self.conn = self.cursor = None

    def do_connect(self, host: str, user: str, password: str, logmech: str) -> None:
        self._close()
        args = {"host": host, "user": user, "password": password}
        if logmech:
            args["logmech"] = logmech
        self.conn = teradatasql.connect(**args)
        self.cursor = self.conn.cursor()
        self.events.put(("connected",))

    def do_disconnect(self) -> None:
        self._close()
        self.events.put(("disconnected",))

    def do_load_columns(self, raw_table: str) -> None:
        try:
            database, table = clean_table_input(raw_table)
        except ValueError as exc:
            self.events.put(("columns_failed", str(exc)))
            return
        columns = get_columns(self.cursor, database, table)
        if not columns:
            self.events.put(("columns_failed",
                             f"Could not find {database}.{table}. Check the spelling, or you may not "
                             "have access to its metadata."))
            return
        self.events.put(("columns", database, table, columns))

    def do_profile(self, database: str, table: str, columns, null_check, top_n: int, output_dir) -> None:
        self.stop_event.clear()
        ui = UiBridge(self.events, self.stop_event)
        path = profile_table(self.cursor, database, table, columns, null_check, top_n, output_dir, ui)
        self.events.put(("finished", str(path) if path else None))


# =========================================================================== #
# Teddy window (dark, cozy, colorful)
# =========================================================================== #
# Each theme: three accent colors (accent / accent2 / accent3) so the window is colorful,
# on warm, low-glare dark backgrounds.
THEMES: dict[str, dict[str, str]] = {
    # honey / sage / dusty rose / slate blue / terracotta on warm cocoa
    "Teddy Honey": {
        "bg": "#1d1511", "card": "#2a1f18", "card2": "#3a2c22", "border": "#54402f",
        "input": "#17110d", "row_alt": "#211812", "nn_bg": "#46361f",
        "fg": "#eadfce", "muted": "#b3a089",
        "accent": "#d9a066", "accent_hover": "#e8b982", "accent2": "#8fb08c", "accent3": "#cf8a8f",
        "accent4": "#7f9fb5", "accent5": "#c9775a", "on_accent": "#1f1209",
        "ok": "#9dbf7a", "warn": "#e0b857", "err": "#e08a7a",
        "danger": "#b5533f", "danger_hover": "#c96a55",
    },
    # rose / caramel / lilac / dusty teal / clay on deep burgundy
    "Cherry Cocoa": {
        "bg": "#1c1116", "card": "#2b1a22", "card2": "#3b2530", "border": "#5a3a47",
        "input": "#150c10", "row_alt": "#22141b", "nn_bg": "#4a3022",
        "fg": "#eddde3", "muted": "#b59ca8",
        "accent": "#d4788f", "accent_hover": "#e196a9", "accent2": "#d9a066", "accent3": "#9c86b8",
        "accent4": "#7fa5b0", "accent5": "#b87a5c", "on_accent": "#220d15",
        "ok": "#9bc49a", "warn": "#dcb764", "err": "#e08e8e",
        "danger": "#b0435a", "danger_hover": "#c55a70",
    },
    # sage / amber / lavender / slate / terracotta on deep green
    "Mint Forest": {
        "bg": "#111a15", "card": "#192720", "card2": "#243629", "border": "#3a5646",
        "input": "#0c140f", "row_alt": "#14201a", "nn_bg": "#3f3a1f",
        "fg": "#e2eee5", "muted": "#92ae9d",
        "accent": "#7fbf9c", "accent_hover": "#9bd0b2", "accent2": "#d9a066", "accent3": "#b496c9",
        "accent4": "#7fa0b8", "accent5": "#c78a6a", "on_accent": "#0a150e",
        "ok": "#a3c97f", "warn": "#dcbc62", "err": "#e0897f",
        "danger": "#b24d4d", "danger_hover": "#c76363",
    },
    # violet / teal / dusty pink / amber / denim on deep indigo
    "Midnight Grape": {
        "bg": "#141122", "card": "#1e1a33", "card2": "#2b2549", "border": "#443d6e",
        "input": "#0f0c1b", "row_alt": "#181429", "nn_bg": "#403828",
        "fg": "#e6e2f3", "muted": "#a29dc4",
        "accent": "#9a86d6", "accent_hover": "#b1a0e6", "accent2": "#6fb7ae", "accent3": "#d595b4",
        "accent4": "#d9a066", "accent5": "#7fa0d0", "on_accent": "#0d0a1c",
        "ok": "#8fd0a8", "warn": "#dcc062", "err": "#e096a3",
        "danger": "#b84560", "danger_hover": "#cf5f78",
    },
}
DEFAULT_THEME = "Teddy Honey"
P: dict[str, str] = dict(THEMES[DEFAULT_THEME])
SETTINGS_PATH = Path.home() / ".teddy_profiler.json"   # remembers the theme only (never passwords)

FONT = ("Segoe UI", 10)
FONT_BOLD = ("Segoe UI", 10, "bold")
FONT_HEAD = ("Segoe UI", 11, "bold")
FONT_TITLE = ("Segoe UI", 26, "bold")
FONT_LOG = ("Consolas", 10)
FONT_TABLE = ("Segoe UI", 11)

LOGMECH_CHOICES = {"Default": "", "LDAP": "LDAP", "Kerberos (KRB5)": "KRB5", "TD2": "TD2"}
MODE_FULL = "\u25CF Full profile"
MODE_NULLNEG = "\u25C6 NULL + negatives"

# The teddy bear: ellipses (center x, center y, radius x, radius y, color) on a 100 x 100 grid.
# "@key" means "use this theme color".
BEAR_SHAPES = [
    (21, 25, 15, 15, "#a8672f"), (79, 25, 15, 15, "#a8672f"),        # ears
    (21, 25, 8, 8, "#f2cfa6"), (79, 25, 8, 8, "#f2cfa6"),            # inner ears
    (50, 54, 38, 35, "#c98a54"),                                       # head
    (50, 67, 18, 14, "#f2cfa6"),                                       # muzzle
    (28, 63, 6, 4, "#f0968f"), (72, 63, 6, 4, "#f0968f"),            # cheeks
    (36, 46, 5, 5.5, "#2a170d"), (64, 46, 5, 5.5, "#2a170d"),        # eyes
    (37.6, 44, 1.8, 1.8, "#ffffff"), (65.6, 44, 1.8, 1.8, "#ffffff"),  # eye shine
    (50, 61, 7, 5, "#3a2216"), (48, 59.5, 2.2, 1.3, "#7a5a48"),      # nose
    (36, 92, 11, 6.5, "@accent3"), (64, 92, 11, 6.5, "@accent3"),    # bow tie
    (50, 92, 5, 5.5, "@accent"),                                       # bow knot
]


def _bear_color(value: str) -> str:
    return P[value[1:]] if value.startswith("@") else value


def shade(color: str, amount: float) -> str:
    """Lighten (amount > 0) or darken (amount < 0) a #rrggbb color."""
    r, g, b = (int(color[i:i + 2], 16) for i in (1, 3, 5))
    target = 255 if amount > 0 else 0
    k = abs(amount)
    return "#%02x%02x%02x" % tuple(round(c + (target - c) * k) for c in (r, g, b))


def draw_bear(canvas: tk.Canvas, size: int) -> None:
    canvas.delete("all")
    k = size / 100
    for cx, cy, rx, ry, color in BEAR_SHAPES:
        canvas.create_oval((cx - rx) * k, (cy - ry) * k, (cx + rx) * k, (cy + ry) * k,
                           fill=_bear_color(color), outline="")
    canvas.create_arc(42 * k, 64 * k, 58 * k, 75 * k, start=200, extent=140, style="arc",
                      outline="#3a2216", width=max(1.5, 2 * k))


def make_bear_icon(size: int = 64) -> tk.PhotoImage:
    """Rasterize the bear into a window/taskbar icon (transparent background)."""
    img = tk.PhotoImage(width=size, height=size)
    scale = 100 / size
    empty: list[tuple[int, int]] = []
    for py in range(size):
        y = (py + 0.5) * scale
        row = []
        for px in range(size):
            x = (px + 0.5) * scale
            color = None
            for cx, cy, rx, ry, col in BEAR_SHAPES:
                if ((x - cx) / rx) ** 2 + ((y - cy) / ry) ** 2 <= 1:
                    color = _bear_color(col)
            if color is None:
                empty.append((px, py))
                color = "#000000"
            row.append(color)
        img.put("{" + " ".join(row) + "}", to=(0, py))
    for px, py in empty:
        img.tk.call(str(img), "transparency", "set", px, py, True)
    return img


def _png_bytes(w: int, h: int, rgba: bytes) -> bytes:
    import struct
    import zlib
    raw = b"".join(b"\x00" + rgba[y * w * 4:(y + 1) * w * 4] for y in range(h))

    def chunk(tag: bytes, data: bytes) -> bytes:
        return (struct.pack(">I", len(data)) + tag + data
                + struct.pack(">I", zlib.crc32(tag + data) & 0xFFFFFFFF))

    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 6, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(raw, 9)) + chunk(b"IEND", b""))


def render_bear_rgba(size: int, samples: int) -> bytes:
    """Smooth (anti-aliased) RGBA picture of the bear, using plain Python only."""
    shapes = [(cx, cy, rx, ry, tuple(int(_bear_color(col)[i:i + 2], 16) for i in (1, 3, 5)))
              for cx, cy, rx, ry, col in BEAR_SHAPES]
    k = 100 / size
    out = bytearray()
    for py in range(size):
        for px in range(size):
            r = g = b = hit = 0
            for sy in range(samples):
                y = (py + (sy + 0.5) / samples) * k
                for sx in range(samples):
                    x = (px + (sx + 0.5) / samples) * k
                    color = None
                    for cx, cy, rx, ry, col in shapes:
                        if ((x - cx) / rx) ** 2 + ((y - cy) / ry) ** 2 <= 1:
                            color = col
                    if color:
                        r += color[0]
                        g += color[1]
                        b += color[2]
                        hit += 1
            if hit:
                out += bytes((r // hit, g // hit, b // hit, round(255 * hit / (samples * samples))))
            else:
                out += b"\x00\x00\x00\x00"
    return bytes(out)


def write_ico(path: Path) -> None:
    """Write a multi-size Windows .ico file of the teddy bear."""
    import struct
    sizes = (16, 24, 32, 48, 64, 128, 256)
    images = []
    for size in sizes:
        samples = 1 if size >= 256 else 2 if size >= 128 else 3 if size >= 64 else 4
        images.append(_png_bytes(size, size, render_bear_rgba(size, samples)))
    header = struct.pack("<HHH", 0, 1, len(sizes))
    offset = 6 + 16 * len(sizes)
    entries = b""
    for size, data in zip(sizes, images):
        entries += struct.pack("<BBBBHHII", 0 if size >= 256 else size, 0 if size >= 256 else size,
                               0, 0, 1, 32, len(data), offset)
        offset += len(data)
    path.write_bytes(header + entries + b"".join(images))


def create_desktop_shortcut() -> str:
    """Create 'Teddy the Profiler' on the Desktop (teddy bear icon, opens this program). Returns its path."""
    if sys.platform != "win32":
        raise RuntimeError("Desktop shortcuts with icons are only supported on Windows.")
    script = Path(__file__).resolve()
    ico = script.with_name("teddy.ico")
    write_ico(ico)
    pythonw = Path(sys.executable).with_name("pythonw.exe")
    target = pythonw if pythonw.exists() else Path(sys.executable)

    def q(text: object) -> str:  # PowerShell single-quote escaping
        return str(text).replace("'", "''")

    ps = (
        "$ErrorActionPreference = 'Stop'; "
        "$desktop = [Environment]::GetFolderPath('Desktop'); "
        "$lnk = Join-Path $desktop 'Teddy the Profiler.lnk'; "
        "$s = (New-Object -ComObject WScript.Shell).CreateShortcut($lnk); "
        f"$s.TargetPath = '{q(target)}'; "
        f"$s.Arguments = '\"{q(script)}\"'; "
        f"$s.WorkingDirectory = '{q(script.parent)}'; "
        f"$s.IconLocation = '{q(ico)},0'; "
        "$s.Description = 'Teddy the Profiler'; "
        "$s.Save(); Write-Output $lnk"
    )
    result = subprocess.run(
        ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-Command", ps],
        capture_output=True, text=True, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    if result.returncode != 0:
        raise RuntimeError((result.stderr or result.stdout or "PowerShell failed").strip()[:300])
    return result.stdout.strip() or "your Desktop"


def load_theme() -> str:
    try:
        name = json.loads(SETTINGS_PATH.read_text(encoding="utf-8")).get("theme")
        return name if name in THEMES else DEFAULT_THEME
    except Exception:
        return DEFAULT_THEME


def save_theme(name: str) -> None:
    try:
        SETTINGS_PATH.write_text(json.dumps({"theme": name}), encoding="utf-8")
    except OSError:
        pass


def dark_dialog(parent: tk.Misc, title: str, message: str, buttons: list[tuple[str, Any]], default: Any) -> Any:
    """Modal dialog in Teddy's colors. buttons = [(label, value), ...]; the first is highlighted."""
    dlg = tk.Toplevel(parent)
    dlg.title(title)
    dlg.configure(bg=P["bg"])
    dlg.transient(parent)
    dlg.resizable(False, False)
    result = {"value": default}

    body = ttk.Frame(dlg, style="Card.TFrame", padding=20)
    body.pack(fill="both", expand=True, padx=12, pady=12)
    ttk.Label(body, text=title, style="CardHead.TLabel").pack(anchor="w", pady=(0, 8))
    ttk.Label(body, text=message, style="Card.TLabel", wraplength=440, justify="left").pack(anchor="w")
    row = ttk.Frame(body, style="Card.TFrame")
    row.pack(anchor="e", pady=(16, 0))

    def pick(value: Any) -> None:
        result["value"] = value
        dlg.destroy()

    for i, (label, value) in enumerate(buttons):
        style = "Accent.TButton" if i == 0 else "TButton"
        ttk.Button(row, text=label, style=style, command=lambda v=value: pick(v)).pack(side="left", padx=(8, 0))

    dlg.update_idletasks()
    x = parent.winfo_rootx() + (parent.winfo_width() - dlg.winfo_width()) // 2
    y = parent.winfo_rooty() + (parent.winfo_height() - dlg.winfo_height()) // 3
    dlg.geometry(f"+{max(x, 0)}+{max(y, 0)}")
    dlg.grab_set()
    dlg.focus_set()
    parent.wait_window(dlg)
    return result["value"]


class App(tk.Tk):
    MIN_W, MIN_H = 960, 760   # layout size below which scrollbars appear

    def __init__(self) -> None:
        super().__init__()
        self.theme_name = load_theme()
        P.update(THEMES[self.theme_name])
        self.title("Teddy  \u2013  Teradata table profiler")
        self.geometry("1200x860")
        self.minsize(640, 480)
        self._need_v = self._need_h = False
        self.configure(bg=P["bg"])
        try:
            self._icon = make_bear_icon(64)
            self.iconphoto(True, self._icon)
        except Exception:
            pass

        self.events: queue.Queue = queue.Queue()
        self.stop_event = threading.Event()
        self.worker = DbWorker(self.events, self.stop_event)
        self.worker.start()

        self.connected = False
        self.busy = False
        self.running = False
        self.columns: list[tuple[str, str]] = []
        self.null_only: set[str] = set()       # columns that get only NULL + negative checks
        self.table_ref: tuple[str, str] | None = None
        self.output_dir = get_downloads_dir()
        self.last_csv: str | None = None
        self._who = ""
        self._says: dict[Any, tuple[str, str]] = {}
        self._bars: list[tuple[tk.Frame, str]] = []

        self._build_style()
        self._build_ui()
        self._refresh()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.after(100, self._pump)

    # ------------------------------------------------------------------ style
    def _build_style(self) -> None:
        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", background=P["bg"], foreground=P["fg"], fieldbackground=P["input"],
                    bordercolor=P["border"], lightcolor=P["border"], darkcolor=P["border"],
                    troughcolor=P["card2"], font=FONT)
        s.configure("TFrame", background=P["bg"])
        s.configure("Card.TFrame", background=P["card"])
        s.configure("TLabel", background=P["bg"], foreground=P["fg"], font=FONT)
        s.configure("Card.TLabel", background=P["card"], foreground=P["fg"])
        s.configure("CardMuted.TLabel", background=P["card"], foreground=P["muted"], font=("Segoe UI", 9))
        s.configure("Muted.TLabel", background=P["bg"], foreground=P["muted"], font=("Segoe UI", 9))
        s.configure("Title.TLabel", font=FONT_TITLE, foreground=P["accent_hover"])
        s.configure("CardHead.TLabel", background=P["card"], foreground=P["fg"], font=FONT_HEAD)
        s.configure("Status.TLabel", background=P["card"], foreground=P["muted"])
        for n, key in (("1", "accent"), ("2", "accent2"), ("3", "accent3")):
            s.configure(f"Badge{n}.TLabel", background=P[key], foreground=P["on_accent"], font=FONT_BOLD)

        s.configure("TEntry", fieldbackground=P["input"], foreground=P["fg"], insertcolor=P["fg"],
                    padding=6, bordercolor=P["border"], lightcolor=P["border"], darkcolor=P["border"])
        s.map("TEntry", bordercolor=[("focus", P["accent2"])], lightcolor=[("focus", P["accent2"])],
              darkcolor=[("focus", P["accent2"])], fieldbackground=[("disabled", P["card2"])],
              foreground=[("disabled", P["muted"])])
        s.configure("TCombobox", fieldbackground=P["input"], background=P["card2"], foreground=P["fg"],
                    arrowcolor=P["fg"], padding=6, bordercolor=P["border"],
                    lightcolor=P["border"], darkcolor=P["border"])
        s.map("TCombobox", fieldbackground=[("readonly", P["input"]), ("disabled", P["card2"])],
              foreground=[("readonly", P["fg"]), ("disabled", P["muted"])],
              selectbackground=[("readonly", P["input"])], selectforeground=[("readonly", P["fg"])],
              bordercolor=[("focus", P["accent2"])])
        self.option_add("*TCombobox*Listbox.background", P["input"])
        self.option_add("*TCombobox*Listbox.foreground", P["fg"])
        self.option_add("*TCombobox*Listbox.selectBackground", P["accent"])
        self.option_add("*TCombobox*Listbox.selectForeground", P["on_accent"])

        s.configure("TButton", background=P["card2"], foreground=P["fg"], padding=(14, 8),
                    borderwidth=0, focusthickness=0, focuscolor=P["card2"], font=FONT)
        s.map("TButton", background=[("disabled", P["card"]), ("active", P["border"])],
              foreground=[("disabled", P["muted"])])
        s.configure("Accent.TButton", background=P["accent"], foreground=P["on_accent"], font=FONT_BOLD,
                    focuscolor=P["accent"])
        s.map("Accent.TButton", background=[("disabled", P["card2"]), ("active", P["accent_hover"])],
              foreground=[("disabled", P["muted"])])
        s.configure("Alt.TButton", background=P["accent2"], foreground=P["on_accent"], font=FONT_BOLD,
                    focuscolor=P["accent2"])
        s.map("Alt.TButton", background=[("disabled", P["card2"]), ("active", shade(P["accent2"], 0.15))],
              foreground=[("disabled", P["muted"])])
        s.configure("AltSmall.TButton", background=P["accent3"], foreground=P["on_accent"],
                    font=("Segoe UI", 9, "bold"), padding=(12, 5), focuscolor=P["accent3"])
        s.map("AltSmall.TButton", background=[("disabled", P["card2"]), ("active", shade(P["accent3"], 0.15))],
              foreground=[("disabled", P["muted"])])
        s.configure("Info.TButton", background=P["accent4"], foreground=P["on_accent"], font=FONT_BOLD,
                    focuscolor=P["accent4"])
        s.map("Info.TButton", background=[("disabled", P["card"]), ("active", shade(P["accent4"], 0.15))],
              foreground=[("disabled", P["muted"])])
        s.configure("Danger.TButton", background=P["danger"], foreground="#ffffff", font=FONT_BOLD,
                    focuscolor=P["danger"])
        s.map("Danger.TButton", background=[("disabled", P["card2"]), ("active", P["danger_hover"])],
              foreground=[("disabled", P["muted"])])
        s.configure("Small.TButton", padding=(12, 5), font=("Segoe UI", 9))
        s.map("Small.TButton", background=[("disabled", P["card"]), ("active", P["border"])],
              foreground=[("disabled", P["muted"])])

        s.configure("Card.TRadiobutton", background=P["card"], foreground=P["fg"],
                    indicatorbackground=P["input"], indicatorforeground=P["accent2"], focuscolor=P["card"])
        s.map("Card.TRadiobutton", background=[("active", P["card"])],
              indicatorcolor=[("selected", P["accent2"]), ("!selected", P["input"])])
        s.configure("Horizontal.TProgressbar", troughcolor=P["card2"], background=P["accent2"],
                    bordercolor=P["card2"], lightcolor=P["accent2"], darkcolor=P["accent2"], thickness=10)
        s.configure("Vertical.TScrollbar", background=P["card2"], troughcolor=P["card"],
                    bordercolor=P["card"], arrowcolor=P["muted"], lightcolor=P["card2"], darkcolor=P["card2"])
        s.map("Vertical.TScrollbar", background=[("active", P["border"])])
        # Wide, brightly colored scrollbar for the column list so it is impossible to miss
        s.configure("Cols.Vertical.TScrollbar", background=P["accent2"], troughcolor=P["card2"],
                    bordercolor=P["card2"], arrowcolor=P["on_accent"], lightcolor=P["accent2"],
                    darkcolor=P["accent2"], arrowsize=20, gripcount=0)
        s.map("Cols.Vertical.TScrollbar", background=[("active", P["accent_hover"])])

        # Column table (Treeview)
        s.configure("Treeview", background=P["input"], fieldbackground=P["input"], foreground=P["fg"],
                    rowheight=32, borderwidth=0, font=FONT_TABLE)
        s.configure("Treeview.Heading", background=P["card2"], foreground=P["accent_hover"], font=FONT_BOLD,
                    relief="flat", padding=(10, 7), borderwidth=0)
        s.map("Treeview.Heading", background=[("active", P["border"])])
        s.map("Treeview", background=[("selected", P["accent"])], foreground=[("selected", P["on_accent"])])

        def fixed_map(option: str):  # works around the Tk 8.6.9 bug that ignores Treeview row tag colors
            return [e for e in s.map("Treeview", query_opt=option) if e[:2] != ("!disabled", "!selected")]
        s.map("Treeview", foreground=fixed_map("foreground"), background=fixed_map("background"))

    def _recolor_tk_widgets(self) -> None:
        self.strip.configure(bg=P["bg"])
        self.viewport.configure(bg=P["bg"])
        for pane in (self.hpane, self.rpane):
            pane.configure(bg=P["bg"])
        for part, key in zip(self.strip_parts, ("accent", "accent2", "accent3", "accent4", "accent5")):
            part.configure(bg=P[key])
        for bar, key in self._bars:
            bar.configure(bg=P[key])
        self.bear.configure(bg=P["bg"])
        draw_bear(self.bear, 66)
        self.log.configure(bg=P["input"], fg=P["fg"], insertbackground=P["fg"],
                           highlightbackground=P["border"])
        for tag, key in (("info", "fg"), ("dim", "muted"), ("ok", "ok"), ("warn", "warn"),
                         ("error", "err"), ("head", "accent4")):
            self.log.tag_configure(tag, foreground=P[key])
        self.tree.tag_configure("full_even", foreground=P["fg"], background=P["input"])
        self.tree.tag_configure("full_odd", foreground=P["fg"], background=P["row_alt"])
        self.tree.tag_configure("nn_even", foreground=P["warn"], background=P["nn_bg"])
        self.tree.tag_configure("nn_odd", foreground=P["warn"], background=P["nn_bg"])
        for cb in (self.cmb_mech, self.cmb_theme):  # already-created drop-down lists keep old colors
            try:
                pop = self.tk.call("ttk::combobox::PopdownWindow", str(cb))
                self.tk.call(f"{pop}.f.l", "configure", "-background", P["input"], "-foreground", P["fg"],
                             "-selectbackground", P["accent"], "-selectforeground", P["on_accent"])
            except tk.TclError:
                pass

    def _apply_theme(self, name: str) -> None:
        if name not in THEMES:
            return
        self.theme_name = name
        P.update(THEMES[name])
        self._build_style()
        self.configure(bg=P["bg"])
        self._recolor_tk_widgets()
        for label, (text, key) in list(self._says.items()):
            label.configure(foreground=P[key])
        save_theme(name)

    def _say(self, label: ttk.Label, text: str, key: str) -> None:
        """Set a status label; `key` names a theme color so it survives theme changes."""
        self._says[label] = (text, key)
        label.configure(text=text, foreground=P[key])

    # ----------------------------------------------------------------- layout
    def _card(self, parent: tk.Misc, step: str, title: str, color_key: str,
              expand: bool = False) -> ttk.Frame:
        wrap = ttk.Frame(parent, style="Card.TFrame")
        wrap.pack(fill="both" if expand else "x", expand=expand, pady=(0, 10))
        bar = tk.Frame(wrap, height=3, bg=P[color_key])
        bar.pack(fill="x")
        self._bars.append((bar, color_key))
        outer = ttk.Frame(wrap, style="Card.TFrame", padding=14)
        outer.pack(fill="both", expand=True)
        head = ttk.Frame(outer, style="Card.TFrame")
        head.pack(fill="x", pady=(0, 10))
        ttk.Label(head, text=step, style=f"Badge{step}.TLabel", width=2, anchor="center").pack(side="left")
        ttk.Label(head, text=title, style="CardHead.TLabel").pack(side="left", padx=(10, 0))
        body = ttk.Frame(outer, style="Card.TFrame")
        body.pack(fill="both" if expand else "x", expand=expand)
        return body

    def _plain_card(self, parent: tk.Misc, color_key: str, expand: bool = False) -> ttk.Frame:
        wrap = ttk.Frame(parent, style="Card.TFrame")
        wrap.pack(fill="both" if expand else "x", expand=expand, pady=(0, 10))
        bar = tk.Frame(wrap, height=3, bg=P[color_key])
        bar.pack(fill="x")
        self._bars.append((bar, color_key))
        inner = ttk.Frame(wrap, style="Card.TFrame", padding=14)
        inner.pack(fill="both", expand=True)
        return inner

    def _build_ui(self) -> None:
        # The whole layout lives in a viewport: it stretches with the window, and scrollbars
        # appear only when the window becomes smaller than the layout needs.
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.viewport = tk.Canvas(self, bg=P["bg"], highlightthickness=0, borderwidth=0)
        self.vbar = ttk.Scrollbar(self, orient="vertical", command=self.viewport.yview)
        self.hbar = ttk.Scrollbar(self, orient="horizontal", command=self.viewport.xview)
        self.viewport.configure(yscrollcommand=self.vbar.set, xscrollcommand=self.hbar.set)
        self.viewport.grid(row=0, column=0, sticky="nsew")
        self.body = ttk.Frame(self.viewport)
        self._body_win = self.viewport.create_window(0, 0, window=self.body, anchor="nw")
        self.viewport.bind("<Configure>", self._on_viewport_resize)
        for sequence in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.bind_all(sequence, self._on_wheel, add="+")

        self.strip = tk.Frame(self.body, height=5, bg=P["bg"])
        self.strip.pack(fill="x")
        self.strip_parts = [tk.Frame(self.strip, height=5) for _ in range(5)]
        for part in self.strip_parts:
            part.pack(side="left", fill="both", expand=True)

        header = ttk.Frame(self.body, padding=(24, 14, 24, 4))
        header.pack(fill="x")
        header.columnconfigure(1, weight=1)
        self.bear = tk.Canvas(header, width=66, height=66, bg=P["bg"], highlightthickness=0)
        self.bear.grid(row=0, column=0, padx=(0, 14))
        titles = ttk.Frame(header)
        titles.grid(row=0, column=1, sticky="w")
        ttk.Label(titles, text="Teddy", style="Title.TLabel").pack(anchor="w")
        picker = ttk.Frame(header)
        picker.grid(row=0, column=2, sticky="e")
        self.btn_shortcut = ttk.Button(picker, text="Create desktop shortcut", style="Small.TButton",
                                       command=self._on_shortcut)
        self.btn_shortcut.pack(side="left", padx=(0, 18))
        ttk.Label(picker, text="Theme", style="Muted.TLabel").pack(side="left", padx=(0, 8))
        self.var_theme = tk.StringVar(value=self.theme_name)
        self.cmb_theme = ttk.Combobox(picker, textvariable=self.var_theme, values=list(THEMES),
                                      state="readonly", width=16)
        self.cmb_theme.pack(side="left")
        self.cmb_theme.bind("<<ComboboxSelected>>", lambda _e: self._apply_theme(self.var_theme.get()))

        main = ttk.Frame(self.body, padding=(24, 10, 24, 20))
        main.pack(fill="both", expand=True)

        # Drag the dividers to resize the panels (the mouse cursor changes over them).
        self.hpane = tk.PanedWindow(main, orient="horizontal", sashwidth=12, sashrelief="ridge",
                                    bg=P["bg"], bd=0, opaqueresize=True)
        self.hpane.pack(fill="both", expand=True)
        left = ttk.Frame(self.hpane)
        right = ttk.Frame(self.hpane)
        self.hpane.add(left, minsize=400, width=500, stretch="never")
        self.hpane.add(right, minsize=430, stretch="always")
        self.rpane = tk.PanedWindow(right, orient="vertical", sashwidth=12, sashrelief="ridge",
                                    bg=P["bg"], bd=0, opaqueresize=True)
        self.rpane.pack(fill="both", expand=True)
        self._run_holder = ttk.Frame(self.rpane)
        log_holder = ttk.Frame(self.rpane)
        self.rpane.add(self._run_holder, stretch="never")
        self.rpane.add(log_holder, minsize=190, stretch="always")

        # ---- Step 1: connect (the form folds away once you are connected)
        c1 = self._card(left, "1", "Connect to Teradata", "accent")
        c1.columnconfigure(0, weight=1)
        self.conn_form = ttk.Frame(c1, style="Card.TFrame")
        self.conn_form.grid(row=0, column=0, sticky="ew")
        form = self.conn_form
        form.columnconfigure(0, weight=1, uniform="f")
        form.columnconfigure(1, weight=1, uniform="f")
        host = TERADATA_HOST.strip()
        self.var_host = tk.StringVar(value="" if host == "YOUR_TERADATA_HOSTNAME" else host)
        self.var_user = tk.StringVar()
        self.var_pass = tk.StringVar()
        initial = next((k for k, v in LOGMECH_CHOICES.items() if v == LOGMECH.strip().upper()), "Default")
        self.var_mech = tk.StringVar(value=initial)

        ttk.Label(form, text="Server", style="Card.TLabel").grid(row=0, column=0, sticky="w")
        ttk.Label(form, text="Username", style="Card.TLabel").grid(row=0, column=1, sticky="w", padx=(10, 0))
        self.ent_host = ttk.Entry(form, textvariable=self.var_host)
        self.ent_host.grid(row=1, column=0, sticky="ew", pady=(2, 8))
        self.ent_user = ttk.Entry(form, textvariable=self.var_user)
        self.ent_user.grid(row=1, column=1, sticky="ew", padx=(10, 0), pady=(2, 8))
        ttk.Label(form, text="Password", style="Card.TLabel").grid(row=2, column=0, sticky="w")
        ttk.Label(form, text="Logon method", style="Card.TLabel").grid(row=2, column=1, sticky="w", padx=(10, 0))
        self.ent_pass = ttk.Entry(form, textvariable=self.var_pass, show="\u2022")
        self.ent_pass.grid(row=3, column=0, sticky="ew", pady=(2, 10))
        self.cmb_mech = ttk.Combobox(form, textvariable=self.var_mech, values=list(LOGMECH_CHOICES),
                                     state="readonly")
        self.cmb_mech.grid(row=3, column=1, sticky="ew", padx=(10, 0), pady=(2, 10))
        self.lbl_who = ttk.Label(c1, text="", style="Card.TLabel")
        self.lbl_who.grid(row=1, column=0, sticky="w", pady=(0, 8))
        row = ttk.Frame(c1, style="Card.TFrame")
        row.grid(row=2, column=0, sticky="ew")
        self.btn_connect = ttk.Button(row, text="Connect", style="Accent.TButton", command=self._on_connect)
        self.btn_connect.pack(side="left")
        self.lbl_conn = ttk.Label(row, text="", style="Status.TLabel")
        self.lbl_conn.pack(side="left", padx=(12, 0))
        self._say(self.lbl_conn, "\u25CF  Not connected", "muted")
        self.ent_pass.bind("<Return>", lambda _e: self._on_connect())
        self.ent_user.bind("<Return>", lambda _e: self.ent_pass.focus_set())

        # ---- Step 2: table
        c2 = self._card(left, "2", "Choose the table", "accent2")
        c2.columnconfigure(0, weight=1)
        self.var_table = tk.StringVar()
        self.ent_table = ttk.Entry(c2, textvariable=self.var_table)
        self.ent_table.grid(row=0, column=0, sticky="ew")
        self.btn_load = ttk.Button(c2, text="Load columns", style="Alt.TButton", command=self._on_load)
        self.btn_load.grid(row=0, column=1, padx=(10, 0))
        ttk.Label(c2, text="Format: DATABASE.TABLE  (e.g. dashboard.sales_revenue)",
                  style="CardMuted.TLabel").grid(row=1, column=0, columnspan=2, sticky="w", pady=(6, 0))
        self.lbl_table = ttk.Label(c2, text="", style="Status.TLabel", wraplength=440, justify="left")
        self.lbl_table.grid(row=2, column=0, columnspan=2, sticky="w", pady=(4, 0))
        self._say(self.lbl_table, "", "muted")
        self.ent_table.bind("<Return>", lambda _e: self._on_load())

        # ---- Step 3: the big, scrollable column list
        c3 = self._card(left, "3", "Choose the check for each column", "accent3", expand=True)
        ttk.Label(c3, text="Every column is profiled in full by default. Click a column to switch it to "
                           "NULL + negatives only (best for IDs). Click again to switch back.",
                  style="CardMuted.TLabel", wraplength=440, justify="left").pack(anchor="w", pady=(0, 8))
        bulk = ttk.Frame(c3, style="Card.TFrame")
        bulk.pack(fill="x", pady=(0, 8))
        self.btn_all = ttk.Button(bulk, text="Select all", style="AltSmall.TButton", command=self._select_all)
        self.btn_all.pack(side="left")
        self.btn_none = ttk.Button(bulk, text="Clear all", style="Small.TButton", command=self._reset_modes)
        self.btn_none.pack(side="left", padx=(8, 0))
        ttk.Label(bulk, text="Select all = NULL + negatives",
                  style="CardMuted.TLabel").pack(side="left", padx=(12, 0))

        # Bottom controls are packed first so the list shrinks (not they) on small windows.
        quick = ttk.Frame(c3, style="Card.TFrame")
        quick.pack(side="bottom", fill="x", pady=(8, 0))
        quick.columnconfigure(1, weight=1)
        ttk.Label(quick, text="Type names:", style="CardMuted.TLabel").grid(row=0, column=0, padx=(0, 8))
        self.var_quick = tk.StringVar()
        self.ent_quick = ttk.Entry(quick, textvariable=self.var_quick)
        self.ent_quick.grid(row=0, column=1, sticky="ew")
        self.btn_quick = ttk.Button(quick, text="Apply", style="AltSmall.TButton", command=self._apply_quick)
        self.btn_quick.grid(row=0, column=2, padx=(8, 0))
        self.ent_quick.bind("<Return>", lambda _e: self._apply_quick())
        self.lbl_sel = ttk.Label(c3, text="", style="CardMuted.TLabel", wraplength=440, justify="left")
        self.lbl_sel.pack(side="bottom", anchor="w", pady=(8, 0))
        self._say(self.lbl_sel, "Load a table to see its columns.", "muted")

        tree_frame = ttk.Frame(c3, style="Card.TFrame")
        tree_frame.pack(fill="both", expand=True)
        self.tree = ttk.Treeview(tree_frame, columns=("name", "type", "mode"), show="headings",
                                 selectmode="none", height=6)
        self.tree.heading("name", text="Column name", anchor="w")
        self.tree.heading("type", text="Type", anchor="w")
        self.tree.heading("mode", text="Check", anchor="w")
        self.tree.column("name", width=170, minwidth=120, anchor="w", stretch=True)
        self.tree.column("type", width=88, minwidth=80, anchor="w", stretch=False)
        self.tree.column("mode", width=172, minwidth=150, anchor="w", stretch=False)
        tsb = ttk.Scrollbar(tree_frame, orient="vertical", command=self.tree.yview,
                            style="Cols.Vertical.TScrollbar")
        self.tree.configure(yscrollcommand=tsb.set)
        tsb.pack(side="right", fill="y", padx=(4, 0))
        self.tree.pack(side="left", fill="both", expand=True)
        self.tree.bind("<Button-1>", self._on_tree_click)

        # ---- Right: run + log
        run = self._plain_card(self._run_holder, "accent4")
        top = ttk.Frame(run, style="Card.TFrame")
        top.pack(fill="x")
        self.btn_start = ttk.Button(top, text="\u25B6  Start profiling", style="Accent.TButton",
                                    command=self._on_start)
        self.btn_start.pack(side="left")
        self.btn_stop = ttk.Button(top, text="Stop", style="Danger.TButton", command=self._on_stop)
        self.btn_stop.pack(side="left", padx=(10, 0))
        self.lbl_run = ttk.Label(top, text="", style="Status.TLabel")
        self.lbl_run.pack(side="left", padx=(16, 0))
        self._say(self.lbl_run, "Idle", "muted")
        self.lbl_run.configure(justify="left")
        top.bind("<Configure>", lambda e: self.lbl_run.configure(wraplength=max(e.width - 290, 100)), add="+")
        opts = ttk.Frame(run, style="Card.TFrame")
        opts.pack(fill="x", pady=(12, 0))
        ttk.Label(opts, text="For full-profile columns, list:", style="Card.TLabel").pack(anchor="w")
        rb = ttk.Frame(opts, style="Card.TFrame")
        rb.pack(anchor="w", pady=(4, 0))
        self.var_mode = tk.StringVar(value="all")
        ttk.Radiobutton(rb, text="All distinct values", value="all", variable=self.var_mode,
                        style="Card.TRadiobutton").pack(side="left")
        ttk.Radiobutton(rb, text=f"Top {TOP_N_VALUES} by count (+ NULL)", value="top",
                        variable=self.var_mode, style="Card.TRadiobutton").pack(side="left", padx=(12, 0))
        self.bar = ttk.Progressbar(run, mode="determinate", maximum=1, value=0)
        self.bar.pack(fill="x", pady=(12, 0))

        log_card = self._plain_card(log_holder, "accent5", expand=True)
        ttk.Label(log_card, text="Activity", style="CardHead.TLabel").pack(anchor="w", pady=(0, 8))
        # Buttons under the log are packed first (at the bottom) so they can never be squeezed out.
        foot = ttk.Frame(log_card, style="Card.TFrame")
        foot.pack(side="bottom", fill="x", pady=(10, 0))
        self.btn_open_csv = ttk.Button(foot, text="Open CSV", style="Info.TButton", command=self._open_csv)
        self.btn_open_csv.pack(side="left")
        self.btn_open_dir = ttk.Button(foot, text="Show in folder", command=self._open_folder)
        self.btn_open_dir.pack(side="left", padx=(10, 0))
        self.lbl_out = ttk.Label(foot, text=f"Reports are saved to: {self.output_dir}",
                                 style="CardMuted.TLabel")
        self.lbl_out.pack(side="left", padx=(14, 0))
        self.lbl_out.configure(justify="left")
        foot.bind("<Configure>", lambda e: self.lbl_out.configure(wraplength=max(e.width - 290, 120)), add="+")
        log_frame = ttk.Frame(log_card, style="Card.TFrame")
        log_frame.pack(fill="both", expand=True)
        self.log = tk.Text(log_frame, wrap="word", height=6, bg=P["input"], fg=P["fg"], insertbackground=P["fg"],
                           relief="flat", font=FONT_LOG, padx=12, pady=10, state="disabled",
                           highlightthickness=1, highlightbackground=P["border"], borderwidth=0)
        lsb = ttk.Scrollbar(log_frame, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=lsb.set)
        self.log.pack(side="left", fill="both", expand=True)
        lsb.pack(side="right", fill="y")
        self.log.tag_configure("head", font=("Consolas", 10, "bold"))


        self._auto_wrap(self.hpane)
        self._recolor_tk_widgets()
        self.after(300, self._fit_run_pane)
        self._log("Hi, I'm Teddy! Connect to Teradata, choose a table, pick the check for each "
                  "column, then press Start.", "dim")

    # ---------------------------------------------------------- responsiveness
    def _auto_wrap(self, widget: tk.Misc) -> None:
        """Make every wrapping label follow the width of the panel it lives in."""
        for child in widget.winfo_children():
            if isinstance(child, ttk.Label):
                try:
                    wrap = int(float(str(child.cget("wraplength")) or 0))
                except ValueError:
                    wrap = 0
                if wrap > 0:
                    parent = child.nametowidget(child.winfo_parent())
                    parent.bind("<Configure>", lambda e, lbl=child: lbl.configure(
                        wraplength=max(e.width - 8, 120)), add="+")
            self._auto_wrap(child)

    def _fit_run_pane(self) -> None:
        """The run card may not be squeezed smaller than its content."""
        self.update_idletasks()
        try:
            self.rpane.paneconfigure(self._run_holder, minsize=self._run_holder.winfo_reqheight())
        except tk.TclError:
            pass

    def _on_viewport_resize(self, event: tk.Event) -> None:
        width, height = max(event.width, self.MIN_W), max(event.height, self.MIN_H)
        self.viewport.itemconfigure(self._body_win, width=width, height=height)
        self.viewport.configure(scrollregion=(0, 0, width, height))
        self._need_v = event.height < self.MIN_H
        self._need_h = event.width < self.MIN_W
        if self._need_v:
            self.vbar.grid(row=0, column=1, sticky="ns")
        else:
            self.vbar.grid_remove()
            self.viewport.yview_moveto(0)
        if self._need_h:
            self.hbar.grid(row=1, column=0, sticky="ew")
        else:
            self.hbar.grid_remove()
            self.viewport.xview_moveto(0)

    def _on_wheel(self, event: tk.Event) -> None:
        if not (self._need_v or self._need_h):
            return
        try:
            widget = self.winfo_containing(event.x_root, event.y_root)
        except (KeyError, tk.TclError):
            return
        if widget is None or widget.winfo_class() in ("Treeview", "Text", "Listbox", "TCombobox"):
            return  # those scroll themselves
        num = getattr(event, "num", None)
        step = -1 if (num == 4 or (num != 5 and getattr(event, "delta", 0) > 0)) else 1
        if (event.state & 0x1) or not self._need_v:   # Shift + wheel scrolls sideways
            self.viewport.xview_scroll(step * 2, "units")
        else:
            self.viewport.yview_scroll(step * 2, "units")

    # ------------------------------------------------------------ small utils
    def _log(self, text: str, level: str = "info") -> None:
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n", level)
        self.log.see("end")
        self.log.configure(state="disabled")

    def _set_conn_status(self, text: str, key: str) -> None:
        self._say(self.lbl_conn, "\u25CF  " + text, key)

    def _paint_row(self, iid: str) -> None:
        idx = int(iid)
        name, code = self.columns[idx]
        nullneg = name in self.null_only
        tag = ("nn_" if nullneg else "full_") + ("even" if idx % 2 == 0 else "odd")
        friendly = TYPE_NAMES.get(code, code) if code else "UNKNOWN"
        self.tree.item(iid, values=(name, friendly, MODE_NULLNEG if nullneg else MODE_FULL), tags=(tag,))

    def _fill_tree(self) -> None:
        self.tree.delete(*self.tree.get_children())
        for i in range(len(self.columns)):
            self.tree.insert("", "end", iid=str(i), values=("", "", ""))
            self._paint_row(str(i))
        self.tree.yview_moveto(0)
        self._update_summary()

    def _update_summary(self) -> None:
        if not self.columns:
            self._say(self.lbl_sel, "Load a table to see its columns.", "muted")
            return
        n_null = len(self.null_only)
        self._say(self.lbl_sel, f"{len(self.columns)} columns in total (scroll the list to see them all)\n"
                                f"{n_null} NULL + negatives only   \u00B7   "
                                f"{len(self.columns) - n_null} full profile", "muted")

    def _on_tree_click(self, event: tk.Event) -> str | None:
        if self.tree.identify_region(event.x, event.y) != "cell":
            return None
        if self.busy or not self.columns:
            return "break"
        iid = self.tree.identify_row(event.y)
        if iid:
            name = self.columns[int(iid)][0]
            self.null_only.symmetric_difference_update({name})
            self._paint_row(iid)
            self._update_summary()
        return "break"

    def _apply_quick(self) -> None:
        if self.busy or not self.columns:
            return
        lookup = {n.casefold(): n for n, _ in self.columns}
        wanted = [x.strip() for x in self.var_quick.get().replace(";", ",").split(",") if x.strip()]
        if not wanted:
            return
        unknown = [x for x in wanted if x.casefold() not in lookup]
        for x in wanted:
            if x.casefold() in lookup:
                self.null_only.add(lookup[x.casefold()])
        for i in range(len(self.columns)):
            self._paint_row(str(i))
        self._update_summary()
        if unknown:
            self._say(self.lbl_sel, "Not found in this table: " + ", ".join(unknown), "err")
        else:
            self.var_quick.set("")

    def _select_all(self) -> None:
        if self.busy or not self.columns:
            return
        self.null_only = {name for name, _ in self.columns}
        for i in range(len(self.columns)):
            self._paint_row(str(i))
        self._update_summary()

    def _reset_modes(self) -> None:
        if self.busy:
            return
        self.null_only.clear()
        for i in range(len(self.columns)):
            self._paint_row(str(i))
        self._update_summary()

    def _refresh(self) -> None:
        idle = not self.busy
        if self.connected:
            self.conn_form.grid_remove()
            self.lbl_who.configure(text=self._who)
            self.lbl_who.grid()
        else:
            self.lbl_who.grid_remove()
            self.conn_form.grid()
        can_edit_conn = (not self.connected) and idle
        for w in (self.ent_host, self.ent_user, self.ent_pass):
            w.configure(state="normal" if can_edit_conn else "disabled")
        self.cmb_mech.configure(state="readonly" if can_edit_conn else "disabled")
        self.btn_connect.configure(text="Disconnect" if self.connected else "Connect",
                                   state="normal" if idle else "disabled")
        can_table = self.connected and idle
        self.btn_load.configure(state="normal" if can_table else "disabled")
        self.ent_table.configure(state="normal" if can_table else "disabled")
        have_cols = bool(self.columns)
        can_cols = have_cols and idle
        self.btn_start.configure(state="normal" if (self.connected and can_cols) else "disabled")
        self.btn_stop.configure(state="normal" if self.running else "disabled")
        for w in (self.btn_quick, self.btn_all, self.btn_none):
            w.configure(state="normal" if can_cols else "disabled")
        self.ent_quick.configure(state="normal" if can_cols else "disabled")
        has_csv = bool(self.last_csv) and Path(self.last_csv).exists()
        self.btn_open_csv.configure(state="normal" if has_csv else "disabled")
        self.btn_open_dir.configure(state="normal" if has_csv else "disabled")

    @staticmethod
    def _open_path(args: list[str] | None = None, path: str | None = None) -> None:
        if path is not None and sys.platform == "win32":
            os.startfile(path)  # type: ignore[attr-defined]
        elif path is not None:
            subprocess.Popen(["open" if sys.platform == "darwin" else "xdg-open", path])
        elif args:
            subprocess.Popen(args)

    # -------------------------------------------------------------- user actions
    def _on_connect(self) -> None:
        if self.busy:
            return
        if self.connected:
            self.busy = True
            self._refresh()
            self.worker.tasks.put(("disconnect", {}))
            return
        host, user, password = self.var_host.get().strip(), self.var_user.get().strip(), self.var_pass.get()
        if not host or not user or not password:
            self._set_conn_status("Enter server, username and password", "err")
            return
        self.busy = True
        self._who = f"{user}  @  {host}"
        self._set_conn_status("Connecting...", "warn")
        self._log(f"Connecting to {host} as {user}...", "dim")
        self._refresh()
        self.worker.tasks.put(("connect", {"host": host, "user": user, "password": password,
                                           "logmech": LOGMECH_CHOICES.get(self.var_mech.get(), "")}))

    def _on_load(self) -> None:
        if self.busy or not self.connected:
            return
        raw = self.var_table.get().strip()
        if not raw:
            self._say(self.lbl_table, "Please type the table as DATABASE.TABLE.", "err")
            return
        self.busy = True
        self._say(self.lbl_table, "Loading columns...", "warn")
        self._refresh()
        self.worker.tasks.put(("load_columns", {"raw_table": raw}))

    def _on_start(self) -> None:
        if self.busy or not self.connected or not self.columns or not self.table_ref:
            return
        database, table = self.table_ref
        null_check = set(self.null_only)
        top_n = TOP_N_VALUES if self.var_mode.get() == "top" else 0
        try:
            self.output_dir.mkdir(parents=True, exist_ok=True)
        except OSError as exc:
            self._log(f"Cannot use output folder {self.output_dir}: {exc}", "error")
            return
        self.busy = self.running = True
        self.last_csv = None
        self.bar.configure(maximum=max(len(self.columns), 1), value=0)
        self._say(self.lbl_run, f"Profiling {database}.{table}...", "warn")
        self._log("", "info")
        self._log(f"=== {database}.{table} ===", "head")
        self._log(f"{len(null_check)} column(s): NULL + negatives only; "
                  f"{len(self.columns) - len(null_check)} column(s): full profile "
                  f"({'top ' + str(top_n) + ' values' if top_n else 'all distinct values'}).", "dim")
        self._refresh()
        self.worker.tasks.put(("profile", {"database": database, "table": table,
                                           "columns": list(self.columns), "null_check": null_check,
                                           "top_n": top_n, "output_dir": self.output_dir}))

    def _on_stop(self) -> None:
        if self.running:
            self.stop_event.set()
            self.btn_stop.configure(state="disabled")
            self._say(self.lbl_run, "Stopping... (waiting for the current query to finish)", "warn")

    def _open_csv(self) -> None:
        if self.last_csv:
            try:
                self._open_path(path=self.last_csv)
            except Exception as exc:
                self._log(f"Could not open the file: {exc}", "error")

    def _open_folder(self) -> None:
        if not self.last_csv:
            return
        try:
            if sys.platform == "win32":
                self._open_path(args=["explorer", f"/select,{self.last_csv}"])
            else:
                self._open_path(path=str(Path(self.last_csv).parent))
        except Exception as exc:
            self._log(f"Could not open the folder: {exc}", "error")

    def _on_shortcut(self) -> None:
        self.btn_shortcut.configure(state="disabled", text="Creating shortcut...")

        def work() -> None:
            try:
                self.events.put(("shortcut", True, create_desktop_shortcut()))
            except Exception as exc:
                self.events.put(("shortcut", False, f"{type(exc).__name__}: {exc}"))

        threading.Thread(target=work, daemon=True).start()

    def _on_close(self) -> None:
        self.stop_event.set()
        self.worker.tasks.put(("quit", {}))
        self.worker.join(timeout=1.5)
        self.destroy()

    # ------------------------------------------------------------ event pump
    def _pump(self) -> None:
        try:
            while True:
                try:
                    event = self.events.get_nowait()
                except queue.Empty:
                    break
                try:
                    self._handle(event)
                except Exception as exc:  # never let a UI glitch kill the pump
                    self._log(f"Internal error: {type(exc).__name__}: {exc}", "error")
        finally:
            self.after(100, self._pump)

    def _handle(self, event: tuple) -> None:
        kind = event[0]
        if kind == "log":
            self._log(event[1], event[2])
        elif kind == "progress":
            _, done, total, text = event
            self.bar.configure(maximum=max(total, 1), value=done)
            self._say(self.lbl_run, text, "warn" if done < total else "ok")
        elif kind == "confirm":
            _, message, reply = event
            answer = dark_dialog(self, "Large table", message,
                                 [("Yes, continue", True), ("No, skip this table", False)], default=False)
            reply.put(bool(answer))
        elif kind == "connected":
            self.busy = False
            self.connected = True
            self._set_conn_status("Connected", "ok")
            self._log("Connected to Teradata.", "ok")
            self.ent_table.focus_set()
        elif kind == "disconnected":
            self.busy = False
            self.connected = False
            self.columns = []
            self.null_only = set()
            self._fill_tree()
            self._set_conn_status("Not connected", "muted")
            self._log("Disconnected.", "dim")
        elif kind == "columns":
            _, database, table, columns = event
            self.busy = False
            self.columns = columns
            self.null_only = set()
            self.table_ref = (database, table)
            self._fill_tree()
            self._say(self.lbl_table, f"Loaded {database}.{table}: {len(columns)} columns.", "ok")
            self._log(f"Loaded {database}.{table} ({len(columns)} columns).", "ok")
        elif kind == "columns_failed":
            self.busy = False
            self.columns = []
            self.null_only = set()
            self._fill_tree()
            self._say(self.lbl_table, event[1], "err")
            self._log(event[1], "error")
        elif kind == "finished":
            self.busy = self.running = False
            self.last_csv = event[1]
            if event[1]:
                self._say(self.lbl_run, "Finished", "ok")
            else:
                self._say(self.lbl_run, "Nothing was saved", "warn")
        elif kind == "cancelled":
            self.busy = self.running = False
            self.bar.configure(value=0)
            self._say(self.lbl_run, "Stopped. No file was saved.", "warn")
            self._log("Stopped by you. No file was saved.", "warn")
        elif kind == "shortcut":
            _, ok, info = event
            self.btn_shortcut.configure(state="normal", text="Create desktop shortcut")
            if ok:
                folder = Path(__file__).resolve().parent
                self._log("Desktop shortcut created: Teddy the Profiler.", "ok")
                dark_dialog(self, "Shortcut created",
                            "\u201CTeddy the Profiler\u201D is now on your Desktop with the teddy icon. "
                            "Double-click it to open Teddy.\n\nPlease keep teddy.pyw (and teddy.ico) in "
                            f"this folder, because the shortcut opens it from there:\n{folder}",
                            [("OK", True)], True)
            else:
                self._log(f"Could not create the shortcut: {info}", "error")
                dark_dialog(self, "Could not create the shortcut", info, [("OK", True)], True)
        elif kind == "task_error":
            _, name, message = event
            self.busy = self.running = False
            if name == "connect":
                self.connected = False
                self._set_conn_status("Could not connect", "err")
                self._log(f"Could not connect: {message}", "error")
                self._log("Check the server name, your username/password, the logon method, "
                          "and that you are on the company network or VPN.", "dim")
            else:
                self._say(self.lbl_run, "Something went wrong", "err")
                self._say(self.lbl_table, "Something went wrong. See the activity log.", "err")
                self._log(f"Error: {message}", "error")
        self._refresh()


def main() -> int:
    if sys.platform == "win32":
        try:  # crisp text on high-DPI screens
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    if teradatasql is None:
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror(
            "Missing component",
            "The Teradata driver is not installed.\n\nOpen Command Prompt and run:\n\n"
            "    py -m pip install teradatasql\n\nThen start Teddy again.")
        return 1
    try:
        App().mainloop()
    except Exception as exc:  # .pyw has no console, so show unexpected errors in a window
        root = tk.Tk()
        root.withdraw()
        messagebox.showerror("Unexpected error", f"{type(exc).__name__}: {exc}")
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
