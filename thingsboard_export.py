"""ThingsBoard PE raw telemetry exporter (ALL keys; monthly XLSX).

Run: py thingsboard_export_all_keys.py
Requires: pip install requests openpyxl tzdata lxml
"""

import calendar
import csv
import getpass
import hashlib
import json
import os
import re
import shutil
import sqlite3
import tempfile
import time
import uuid
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import requests
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill

# ================= CONFIGURATION =================
TB_URL = "https://cranes.asia/"
TIMEZONE = ZoneInfo("Asia/Kuala_Lumpur")
PAGE_SIZE = 1000             # readings per key per API response
KEYS_PER_REQUEST = 5         # how many keys are requested together in one request
# Adaptive window: start with WINDOW_HOURS_START. If the server returns 500 "Request timeout",
# the window is halved and the same window is retried. After several successes in a row,
# the window grows again (never above WINDOW_HOURS_MAX).
WINDOW_HOURS_START = 24
WINDOW_HOURS_MIN = 0.25      # 15 minutes; if even this times out, the server really can't cope
WINDOW_HOURS_MAX = 24 * 7
GROW_AFTER_SUCCESSES = 3     # successful windows in a row before the window is enlarged
TIMEOUT_COOLDOWN_SECONDS = 5 # short pause after a timeout so the server can recover
REQUEST_DELAY_SECONDS = 0.1  # minimum pause before each GET
MAX_ATTEMPTS = 4
SKIP_COMPLETED_MONTHS = True
RECHECK_NO_DATA_MONTHS = True # recheck in case historical data was added
PROGRESS_INTERVAL_SECONDS = 12
EXCEL_MAX_ROWS = 1_048_576   # including the header
STAGING_DIR = None           # folder for the temp SQLite DB; None = system temp folder on the internal SSD (fast)
SQLITE_CACHE_MB = 32         # RAM for the SQLite cache (tested: 16 vs 256 MB made no speed difference on SSD)
# =================================================


def ask_int(prompt, minimum, maximum):
    while True:
        try:
            value = int(input(prompt).strip())
            if minimum <= value <= maximum:
                return value
        except ValueError:
            pass
        print(f"Please enter a number between {minimum} and {maximum}.")


class ServerTimeout(Exception):
    """ThingsBoard gave up on the query (500 "Request timeout"): the request is too heavy right now."""


def is_tb_timeout(response):
    try:
        return "timeout" in str(response.json().get("message", "")).lower()
    except (ValueError, AttributeError):
        return False


def fmt_window(td):
    minutes = int(td.total_seconds() // 60)
    return f"{minutes // 60}h {minutes % 60:02d}m" if minutes >= 60 else f"{minutes}m"


class ThingsBoard:
    def __init__(self, url, username, password):
        self.url = url.rstrip("/")
        self.username = username
        self.password = password
        self.session = requests.Session()
        self.requests_count = 0
        self.login()

    def login(self):
        response = self.session.post(
            self.url + "/api/auth/login",
            json={"username": self.username, "password": self.password},
            timeout=(10, 30),
        )
        response.raise_for_status()
        self.session.headers["X-Authorization"] = "Bearer " + response.json()["token"]

    def get(self, path, params=None):
        refreshed = False
        for attempt in range(1, MAX_ATTEMPTS + 1):
            time.sleep(REQUEST_DELAY_SECONDS)
            try:
                self.requests_count += 1
                response = self.session.get(self.url + path, params=params, timeout=(10, 60))
                if response.status_code == 401 and not refreshed:
                    self.login()
                    refreshed = True
                    continue
                if response.status_code == 500 and is_tb_timeout(response):
                    # Retrying the same heavy query only waits another 30s; let the caller shrink it.
                    raise ServerTimeout(path)
                if response.status_code in (429, 500, 502, 503, 504):
                    if attempt == MAX_ATTEMPTS:
                        response.raise_for_status()
                    retry_header = response.headers.get("Retry-After")
                    try:
                        pause = min(120, max(1, float(retry_header)))
                    except (TypeError, ValueError):
                        pause = min(60, 2 ** attempt)
                    print(f"\nHTTP {response.status_code}; backing off {pause:.0f}s", flush=True)
                    time.sleep(pause)
                    continue
                response.raise_for_status()
                return response.json()
            except requests.Timeout:
                raise ServerTimeout(path)
            except requests.ConnectionError:
                if attempt == MAX_ATTEMPTS:
                    raise
                time.sleep(min(60, 2 ** attempt))
        raise RuntimeError("ThingsBoard API failed after maximum retries")


def month_bounds(year, month):
    start = datetime(year, month, 1, tzinfo=TIMEZONE)
    end = datetime(year + (month == 12), month % 12 + 1, 1, tzinfo=TIMEZONE)
    return start, end


_PLAIN_NUMBER = re.compile(r"-?\d+(\.\d+)?")
_NUMERIC = re.compile(r"-?(?:0|[1-9]\d*)(?:\.\d+)?(?:[eE][+-]?\d+)?")
_NON_DIGIT = re.compile(r"[^0-9]")


def safe_excel(raw):
    if raw is None or isinstance(raw, (int, float, bool)):
        return raw
    if isinstance(raw, (dict, list)):
        raw = json.dumps(raw, ensure_ascii=False)
    # Device strings can carry hidden control characters (e.g. a trailing NUL byte)
    # that Excel rejects with IllegalCharacterError; drop them.
    val = ILLEGAL_CHARACTERS_RE.sub("", str(raw))
    # Prevent untrusted device values from becoming spreadsheet formulas.
    if val.lstrip().startswith(("=", "+", "-", "@")) and not _PLAIN_NUMBER.fullmatch(val.strip()):
        return "'" + val
    if _NUMERIC.fullmatch(val.strip()):
        # Preserve large IDs and leading-zero strings, which Excel otherwise changes.
        if len(_NON_DIGIT.sub("", val)) <= 15:
            try:
                return float(val) if any(c in val.lower() for c in (".", "e")) else int(val)
            except ValueError:
                pass
    return val


def open_staging_db(year, month):
    """Temp SQLite used only to pivot key-by-key API data into timestamp rows.

    It is thrown away after every month (and a month always restarts from zero),
    so crash-safety features (journal, fsync) are switched off for speed. This
    does not affect the XLSX: it is only written after every page was stored.
    """
    folder = Path(tempfile.mkdtemp(prefix=f"tb_export_{year}_{month:02d}_", dir=STAGING_DIR))
    db = sqlite3.connect(folder / "staging.sqlite")
    db.execute("PRAGMA journal_mode=OFF")
    db.execute("PRAGMA synchronous=OFF")
    db.execute("PRAGMA locking_mode=EXCLUSIVE")
    db.execute(f"PRAGMA cache_size=-{SQLITE_CACHE_MB * 1024}")
    # WITHOUT ROWID: rows are stored once, already sorted by (ts, key_id), so the
    # final ORDER BY is a straight scan with no sorting.
    db.execute("CREATE TABLE readings (ts INTEGER NOT NULL, key_id INTEGER NOT NULL, "
               "value TEXT NOT NULL, PRIMARY KEY(ts, key_id)) WITHOUT ROWID")
    return folder, db


def save_xlsx(db, keys, year, month, output):
    book = Workbook(write_only=True)
    cursor = db.execute("SELECT ts, key_id, value FROM readings ORDER BY ts, key_id")
    sheet = None
    sheet_number = 0
    rows_in_sheet = EXCEL_MAX_ROWS
    rows_written = 0
    previous_ts = None
    key_count = len(keys)
    row_values = [None] * key_count

    def create_sheet():
        nonlocal sheet, sheet_number, rows_in_sheet
        sheet_number += 1
        sheet = book.create_sheet(f"{calendar.month_abbr[month]}_{sheet_number}")
        title_cells = []
        for value in ["Timestamp (Malaysia)", "Timestamp (Unix ms)"] + keys:
            cell = WriteOnlyCell(sheet, value=ILLEGAL_CHARACTERS_RE.sub("", value))
            cell.font = Font(color="FFFFFF", bold=True)
            cell.fill = PatternFill("solid", fgColor="176B74")
            title_cells.append(cell)
        sheet.append(title_cells)
        rows_in_sheet = 1

    def write_record(ts, values):
        nonlocal rows_in_sheet, rows_written
        if rows_in_sheet >= EXCEL_MAX_ROWS:
            create_sheet()
        local = datetime.fromtimestamp(ts / 1000, tz=TIMEZONE).replace(tzinfo=None)
        date_cell = WriteOnlyCell(sheet, value=local)
        date_cell.number_format = "yyyy-mm-dd hh:mm:ss.000"
        sheet.append([date_cell, ts] + [safe_excel(v) for v in values])
        rows_in_sheet += 1
        rows_written += 1

    create_sheet()
    for ts, key_id, value in cursor:
        if previous_ts is not None and ts != previous_ts:
            write_record(previous_ts, row_values)
            row_values = [None] * key_count
        previous_ts = ts
        row_values[key_id] = json.loads(value)
    if previous_ts is not None:
        write_record(previous_ts, row_values)
    if not rows_written:
        return 0
    temp_path = output.with_name(output.name + ".partial.xlsx")
    try:
        book.save(temp_path)
        os.replace(temp_path, output)
    finally:
        temp_path.unlink(missing_ok=True)
    return rows_written


def export_month(tb, device_id, year, month, keys, out_dir, label):
    start, end = month_bounds(year, month)
    out_file = out_dir / f"TB_{device_id[:8]}_{year}_{month:02d}.xlsx"
    # Leftovers from the old version (staging DB used to live next to the XLSX files).
    for leftover in (f".{year}_{month:02d}.inprogress.sqlite", f".{year}_{month:02d}.inprogress.sqlite-journal"):
        (out_dir / leftover).unlink(missing_ok=True)
    # Every month starts with a brand-new empty DB: partial data is never reused.
    staging_folder, db = open_staging_db(year, month)
    key_index = {key: i for i, key in enumerate(keys)}
    downloaded = 0
    page_count = 0
    start_requests = tb.requests_count
    t0 = time.monotonic()
    last_print = 0
    window = timedelta(hours=WINDOW_HOURS_START)
    min_window = timedelta(hours=WINDOW_HOURS_MIN)
    max_window = timedelta(hours=WINDOW_HOURS_MAX)
    month_seconds = (end - start).total_seconds()
    try:
        window_start = start
        win = 0
        streak = 0
        ceiling = max_window  # never grow back to a window size that already timed out
        while window_start < end:
            window_end = min(window_start + window, end)
            begin = int(window_start.timestamp() * 1000)
            finish = int(window_end.timestamp() * 1000) - 1
            win_values = 0
            try:
                # Each key remembers the next timestamp it still needs. Keys that share the
                # same cursor (usually all of them, since a device sends its keys together)
                # are fetched in ONE request instead of one request per key.
                cursors = {key: begin for key in keys}
                while cursors:
                    groups = {}
                    for key, cur in cursors.items():
                        groups.setdefault(cur, []).append(key)
                    cursors = {}
                    for cur, group in sorted(groups.items()):
                        for i in range(0, len(group), KEYS_PER_REQUEST):
                            chunk = group[i:i + KEYS_PER_REQUEST]
                            payload = tb.get(
                                f"/api/plugins/telemetry/DEVICE/{device_id}/values/timeseries",
                                {"keys": ",".join(chunk), "startTs": cur, "endTs": finish,
                                 "limit": PAGE_SIZE, "agg": "NONE", "orderBy": "ASC"},
                            )
                            page_count += 1
                            for key in chunk:
                                points = payload.get(key, [])
                                if not points:
                                    continue  # no (more) data for this key in this window
                                ts_list = [int(p["ts"]) for p in points]
                                if ts_list != sorted(ts_list) or ts_list[0] < cur or ts_list[-1] > finish:
                                    raise RuntimeError(f"Unexpected API timestamp ordering for {key}")
                                if len(points) >= PAGE_SIZE and ts_list.count(ts_list[-1]) > 1:
                                    raise RuntimeError(f"Unsafe page boundary (same timestamp repeated): {key}")
                                key_id = key_index[key]
                                db.executemany(
                                    "INSERT OR REPLACE INTO readings(ts,key_id,value) VALUES (?,?,?)",
                                    [(ts, key_id, json.dumps(p.get("value"), ensure_ascii=False))
                                     for ts, p in zip(ts_list, points)],
                                )
                                win_values += len(points)
                                if len(points) >= PAGE_SIZE:  # page full -> more data may remain
                                    if ts_list[-1] + 1 <= cur:
                                        raise RuntimeError(f"Pagination did not advance: {key}")
                                    cursors[key] = ts_list[-1] + 1
                            now = time.monotonic()
                            if now - last_print >= PROGRESS_INTERVAL_SECONDS:
                                reached = datetime.fromtimestamp(cur / 1000, tz=TIMEZONE).strftime("%d %b %H:%M")
                                print(f"  {calendar.month_name[month]} | window {fmt_window(window)} "
                                      f"| up to {reached} | values {downloaded + win_values:,} "
                                      f"| API {tb.requests_count - start_requests:,} "
                                      f"| {int(now-t0)}s", flush=True)
                                last_print = now
                    db.commit()
            except ServerTimeout:
                # Rows already inserted for this window are harmless: the retry re-inserts the
                # same (ts, key) pairs with INSERT OR REPLACE. Only the counter is rolled back.
                db.commit()
                streak = 0
                if window <= min_window:
                    raise RuntimeError(f"Server still times out with a {fmt_window(window)} window; "
                                       "server overloaded, try again later")
                ceiling = min(ceiling, window / 2)
                window = max(min_window, window / 2)
                print(f"  {calendar.month_name[month]} | server timeout -> window shrunk to "
                      f"{fmt_window(window)}, retrying from "
                      f"{window_start.strftime('%d %b %H:%M')}", flush=True)
                time.sleep(TIMEOUT_COOLDOWN_SECONDS)
                continue
            win += 1
            downloaded += win_values
            window_start = window_end
            streak += 1
            if streak >= GROW_AFTER_SUCCESSES and window < ceiling:
                window = min(ceiling, window * 2)
                streak = 0
            done_pct = (window_start - start).total_seconds() / month_seconds * 100
            print(f"  {calendar.month_name[month]} | {done_pct:5.1f}% | windows done {win} "
                  f"| values {downloaded:,} | API {tb.requests_count-start_requests:,} "
                  f"| {int(time.monotonic()-t0)}s", flush=True)
        download_seconds = time.monotonic() - t0
        if db.execute("SELECT 1 FROM readings LIMIT 1").fetchone() is None:
            return {"status": "NO DATA", "rows": 0, "values": 0, "requests": tb.requests_count-start_requests,
                    "seconds": round(time.monotonic()-t0, 1), "details": "All device keys queried; no readings"}
        t_xlsx = time.monotonic()
        print(f"  {calendar.month_name[month]} | download done in {download_seconds:.0f}s | writing XLSX...",
              flush=True)
        rows = save_xlsx(db, keys, year, month, out_file)
        print(f"  {calendar.month_name[month]} | XLSX written in {time.monotonic()-t_xlsx:.0f}s", flush=True)
        return {"status": "SUCCESS", "rows": rows, "values": downloaded,
                "requests": tb.requests_count-start_requests,
                "seconds": round(time.monotonic()-t0, 1), "details": str(out_file)}
    finally:
        db.close()
        shutil.rmtree(staging_folder, ignore_errors=True)


def save_summary(out_dir, results):
    path = out_dir / "MONTHLY_SUMMARY.csv"
    with path.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        writer.writerow(["Month", "Status", "Timestamp rows", "Raw readings", "API requests", "Seconds", "Details"])
        for month in sorted(results):
            item = results[month]
            writer.writerow([calendar.month_name[month], item["status"], item.get("rows", 0),
                             item.get("values", 0), item.get("requests", 0), item.get("seconds", 0),
                             item.get("details", "")])


def main():
    print("=" * 62)
    print("THINGSBOARD RAW TELEMETRY EXPORT - ALL KEYS")
    print("=" * 62)
    while True:
        try:
            device_id = str(uuid.UUID(input("Device ID: ").strip()))
            break
        except ValueError:
            print("Enter the full device UUID.")
    year = ask_int("Year (YYYY): ", 2000, 2100)
    while True:
        first = ask_int("Start month (1-12): ", 1, 12)
        last = ask_int("End month (1-12): ", 1, 12)
        if first <= last:
            break
        print("End month must be greater than or equal to start month.")
    print(f"Selected period: {calendar.month_name[first]} - {calendar.month_name[last]} {year}")
    username = os.getenv("TB_USERNAME") or input("ThingsBoard email: ").strip()
    password = os.getenv("TB_PASSWORD") or getpass.getpass("ThingsBoard password: ")
    tb = ThingsBoard(TB_URL, username, password)
    try:
        all_keys = sorted(tb.get(f"/api/plugins/telemetry/DEVICE/{device_id}/keys/timeseries"))
        if not all_keys:
            raise SystemExit("No telemetry keys available or insufficient permissions.")
        keys = all_keys
        print(f"\nAutomatically exporting ALL {len(keys)} telemetry keys.")
        signature = hashlib.sha256(json.dumps(keys, ensure_ascii=False).encode("utf-8")).hexdigest()[:8]
        out_dir = Path("exports") / f"TB_{device_id[:8]}_{year}_{signature}"
        out_dir.mkdir(parents=True, exist_ok=True)
        (out_dir / "ALL_KEYS.txt").write_text("\n".join(keys) + "\n", encoding="utf-8")
        print(f"\nOutput: {out_dir.resolve()}")
        print(f"{len(keys)} total keys | {PAGE_SIZE} readings/page | up to {KEYS_PER_REQUEST} keys/request | "
              f"adaptive window {WINDOW_HOURS_START}h (min {fmt_window(timedelta(hours=WINDOW_HOURS_MIN))}) | {REQUEST_DELAY_SECONDS}s delay | 1 request at a time")
        summary_path = out_dir / "MONTHLY_SUMMARY.csv"
        results = {}
        if summary_path.exists():
            with summary_path.open(encoding="utf-8-sig", newline="") as file:
                for row in csv.DictReader(file):
                    try:
                        m = list(calendar.month_name).index(row["Month"])
                        results[m] = {"status": row["Status"], "rows": int(row["Timestamp rows"]),
                                      "values": int(row["Raw readings"]), "requests": int(row["API requests"]),
                                      "seconds": float(row["Seconds"]), "details": row["Details"]}
                    except (KeyError, ValueError):
                        continue
        total = last-first+1
        for i, month in enumerate(range(first, last+1), start=1):
            old = results.get(month)
            existing_xlsx = out_dir / f"TB_{device_id[:8]}_{year}_{month:02d}.xlsx"
            if (SKIP_COMPLETED_MONTHS and old and old["status"] == "SUCCESS" and existing_xlsx.exists()):
                print(f"\n[{i:02d}/{total:02d}] {calendar.month_name[month]}: SKIPPED (previous SUCCESS)")
                continue
            if (not RECHECK_NO_DATA_MONTHS and old and old["status"] == "NO DATA"):
                print(f"\n[{i:02d}/{total:02d}] {calendar.month_name[month]}: SKIPPED (previous NO DATA)")
                continue
            print(f"\n[{i:02d}/{total:02d}] {calendar.month_name[month]}: START", flush=True)
            try:
                result = export_month(tb, device_id, year, month, keys, out_dir, i)
            except KeyboardInterrupt:
                result = {"status": "INTERRUPTED", "rows": 0, "values": 0, "requests": 0,
                          "seconds": 0, "details": "Stopped by Ctrl+C; incomplete month not saved"}
                results[month] = result
                save_summary(out_dir, results)
                print("\nInterrupted. Previously completed months remain saved.")
                break
            except Exception as error:
                result = {"status": "FAILED", "rows": 0, "values": 0, "requests": 0,
                          "seconds": 0, "details": f"{type(error).__name__}: {error}"}
                print("  ERROR:", result["details"])
            results[month] = result
            save_summary(out_dir, results)
            print(f"[{i:02d}/{total:02d}] {calendar.month_name[month]}: "
                  f"{result['status']} | {result['rows']:,} rows | {result['values']:,} values", flush=True)
        print("\nMONTHLY STATUS:")
        for month in range(first, last+1):
            info = results.get(month, {"status": "NOT RUN", "rows": 0})
            print(f"  {calendar.month_name[month]:10} {info['status']:12} {info['rows']:>10,} rows")
        print("Summary:", summary_path.resolve())
    finally:
        tb.session.close()


if __name__ == "__main__":
    main()
