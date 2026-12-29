from __future__ import annotations

import io
import json
import os
import queue
import sqlite3
import sys
import threading
import time
import urllib.request
import uuid
from collections import defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time as dt_time, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable, Iterable

from openpyxl import load_workbook
from PySide6.QtCore import QDate, QDateTime, QThread, QTimer, Qt, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QPalette
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDateEdit,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)


APP_NAME = "TBSProductivity"
APP_VERSION = "0.2.9"
REPO = "tinhdo-maker/TBS-Productivity"
WMS_URL = "https://wms.ssc.shopee.vn"
WMS_API = f"{WMS_URL}/api/v2/apps"
REMINDER_HOURS = (7, 13, 22)
HCMC = timezone(timedelta(hours=7))


@dataclass(frozen=True)
class OperationRow:
    warehouse: str
    task_id: str
    operator_email: str
    operated_at: datetime
    actual_qty: float


@dataclass(frozen=True)
class HourMetric:
    warehouse: str
    operator_email: str
    hour_start: datetime
    actual_qty: float
    active_seconds: int

    @property
    def rate(self) -> float | None:
        if self.active_seconds <= 0:
            return None
        return self.actual_qty / (self.active_seconds / 3600)


def _as_datetime(value: object) -> datetime | None:
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, dt_time.min)
    if value is None:
        return None
    text = str(value).strip()
    if not text:
        return None
    try:
        return datetime.fromisoformat(text.replace("Z", "+00:00")).replace(tzinfo=None)
    except ValueError:
        for fmt in ("%Y-%m-%d %H:%M:%S", "%Y/%m/%d %H:%M:%S", "%d/%m/%Y %H:%M:%S"):
            try:
                return datetime.strptime(text, fmt)
            except ValueError:
                continue
    return None


def _as_qty(value: object) -> float:
    if value is None or value == "":
        return 0.0
    if isinstance(value, str):
        value = value.strip().replace(",", "")
    try:
        return float(Decimal(str(value)))
    except (InvalidOperation, ValueError):
        return 0.0


def parse_report(source: str | Path | io.BytesIO) -> list[OperationRow]:
    """Read the WMS export rows needed for hourly productivity."""
    workbook = load_workbook(source, read_only=True, data_only=True)
    required = {"whs", "task id", "actual qty", "last operator", "last operate time"}
    found: list[OperationRow] = []
    selected = False
    try:
        for worksheet in workbook.worksheets:
            worksheet.reset_dimensions()
            iterator = worksheet.iter_rows(values_only=True)
            header = next(iterator, None)
            if not header:
                continue
            columns = {
                str(value).strip().casefold(): index
                for index, value in enumerate(header)
                if value is not None
            }
            if not required.issubset(columns):
                continue
            selected = True
            for row in iterator:
                if not row or all(cell is None for cell in row):
                    continue
                operator = str(row[columns["last operator"]] or "").strip()
                operated_at = _as_datetime(row[columns["last operate time"]])
                if not operator or operated_at is None:
                    continue
                warehouse = str(row[columns["whs"]] or "").strip()
                task_id = str(row[columns["task id"]] or "").strip()
                qty = _as_qty(row[columns["actual qty"]])
                found.append(OperationRow(warehouse, task_id, operator, operated_at, qty))
            break
    finally:
        workbook.close()
    if not selected:
        raise ValueError("Không thấy sheet có WHS, Task ID, Actual Qty, Last Operator và Last Operate Time.")
    return found


def _hour_start(value: datetime) -> datetime:
    return value.replace(minute=0, second=0, microsecond=0)


def calculate_metrics(
    rows: Iterable[OperationRow],
    range_start: datetime | None = None,
    range_end: datetime | None = None,
) -> list[HourMetric]:
    """Sum items by event hour and measure elapsed time from task/event timestamps.

    Task spans are clipped at hour boundaries. For several task IDs in one hour,
    their measured intervals are merged with that hour's first-to-last envelope.
    This lets a task from 02:50 to 03:05 contribute 10 minutes and 5 minutes.
    """
    items: dict[tuple[str, str, datetime], float] = defaultdict(float)
    intervals: dict[tuple[str, str, datetime], list[tuple[datetime, datetime]]] = defaultdict(list)
    events: dict[tuple[str, str, datetime], list[datetime]] = defaultdict(list)
    task_times: dict[tuple[str, str, str], list[datetime]] = defaultdict(list)

    for row in rows:
        hour = _hour_start(row.operated_at)
        key = (row.warehouse, row.operator_email, hour)
        in_range = (range_start is None or row.operated_at >= range_start) and (range_end is None or row.operated_at < range_end)
        if in_range:
            items[key] += row.actual_qty
            events[key].append(row.operated_at)
        if row.task_id:
            task_times[(row.warehouse, row.operator_email, row.task_id)].append(row.operated_at)

    for (warehouse, operator, hour), stamps in events.items():
        first, last = min(stamps), max(stamps)
        if last > first:
            intervals[(warehouse, operator, hour)].append((first, last))

    for (warehouse, operator, _task_id), stamps in task_times.items():
        first, last = min(stamps), max(stamps)
        if last <= first:
            continue
        cursor = _hour_start(first)
        last_hour = _hour_start(last)
        while cursor <= last_hour:
            left = max(first, cursor, range_start) if range_start is not None else max(first, cursor)
            right = min(last, cursor + timedelta(hours=1), range_end) if range_end is not None else min(last, cursor + timedelta(hours=1))
            if right > left:
                intervals[(warehouse, operator, cursor)].append((left, right))
            cursor += timedelta(hours=1)

    metrics: list[HourMetric] = []
    for key in set(items) | set(intervals):
        merged: list[list[datetime]] = []
        for left, right in sorted(intervals.get(key, [])):
            if not merged or left > merged[-1][1]:
                merged.append([left, right])
            elif right > merged[-1][1]:
                merged[-1][1] = right
        seconds = sum(int((right - left).total_seconds()) for left, right in merged)
        metrics.append(HourMetric(key[0], key[1], key[2], items.get(key, 0.0), seconds))
    return sorted(metrics, key=lambda item: (item.hour_start, item.operator_email.casefold()))


def app_data_dir() -> Path:
    if os.name == "nt":
        base = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
    else:
        base = Path(os.environ.get("XDG_DATA_HOME", Path.home() / ".local" / "share"))
    path = base / APP_NAME
    path.mkdir(parents=True, exist_ok=True)
    return path


class LocalStore:
    """Machine-local history; there is no remote or shared database."""

    def __init__(self) -> None:
        self.path = app_data_dir() / "history.sqlite3"
        self._initialize()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path)
        connection.row_factory = sqlite3.Row
        return connection

    def _initialize(self) -> None:
        with self._connect() as db:
            db.executescript(
                """
                CREATE TABLE IF NOT EXISTS operation_rows (
                    row_id INTEGER PRIMARY KEY AUTOINCREMENT,
                    warehouse TEXT NOT NULL,
                    hour_start TEXT NOT NULL,
                    task_id TEXT NOT NULL,
                    operator_email TEXT NOT NULL,
                    operated_at TEXT NOT NULL,
                    actual_qty REAL NOT NULL
                );
                CREATE INDEX IF NOT EXISTS idx_rows_whs_time ON operation_rows(warehouse, operated_at);
                CREATE TABLE IF NOT EXISTS watchlist (
                    warehouse TEXT NOT NULL,
                    ops_id TEXT NOT NULL,
                    email TEXT,
                    PRIMARY KEY (warehouse, ops_id)
                );
                CREATE TABLE IF NOT EXISTS reminder_state (
                    warehouse TEXT NOT NULL,
                    reminder_key TEXT NOT NULL,
                    handled_at TEXT NOT NULL,
                    PRIMARY KEY (warehouse, reminder_key)
                );
                CREATE TABLE IF NOT EXISTS scheduled_runs (
                    warehouse TEXT NOT NULL,
                    hour_key TEXT NOT NULL,
                    PRIMARY KEY (warehouse, hour_key)
                );
                CREATE TABLE IF NOT EXISTS hourly_fetches (
                    warehouse TEXT NOT NULL,
                    hour_start TEXT NOT NULL,
                    fetched_at TEXT NOT NULL,
                    row_count INTEGER NOT NULL,
                    task_id TEXT NOT NULL DEFAULT '',
                    PRIMARY KEY (warehouse, hour_start)
                );
                CREATE TABLE IF NOT EXISTS daily_backfills (
                    warehouse TEXT NOT NULL,
                    day TEXT NOT NULL,
                    fetched_at TEXT NOT NULL,
                    task_id TEXT NOT NULL DEFAULT '',
                    PRIMARY KEY (warehouse, day)
                );
                """
            )

    def warehouses(self) -> list[str]:
        with self._connect() as db:
            rows = db.execute("SELECT DISTINCT warehouse FROM operation_rows WHERE warehouse<>'' ORDER BY warehouse").fetchall()
        return [row[0] for row in rows]

    def replace_report_rows(
        self,
        rows: Iterable[OperationRow],
        replace_empty_hours: Iterable[tuple[str, datetime]] = (),
        task_id: str = "",
    ) -> tuple[int, set[str]]:
        grouped: dict[tuple[str, datetime], list[OperationRow]] = defaultdict(list)
        for row in rows:
            grouped[(row.warehouse, _hour_start(row.operated_at))].append(row)
        all_hours = set(grouped) | {(warehouse, _hour_start(hour)) for warehouse, hour in replace_empty_hours}
        with self._connect() as db:
            for warehouse, hour in all_hours:
                values = grouped.get((warehouse, hour), [])
                hour_key = hour.isoformat(timespec="seconds")
                db.execute("DELETE FROM operation_rows WHERE warehouse=? AND hour_start=?", (warehouse, hour_key))
                db.executemany(
                    "INSERT INTO operation_rows(warehouse,hour_start,task_id,operator_email,operated_at,actual_qty) VALUES(?,?,?,?,?,?)",
                    [
                        (r.warehouse, hour_key, r.task_id, r.operator_email, r.operated_at.isoformat(sep=" ", timespec="seconds"), r.actual_qty)
                        for r in values
                    ],
                )
                db.execute(
                    "INSERT OR REPLACE INTO hourly_fetches(warehouse,hour_start,fetched_at,row_count,task_id) VALUES(?,?,?,?,?)",
                    (warehouse, hour_key, datetime.now().isoformat(timespec="seconds"), len(values), task_id),
                )
        return len(all_hours), {warehouse for warehouse, _ in all_hours}

    def has_hour(self, warehouse: str, hour: datetime) -> bool:
        hour_key = _hour_start(hour).isoformat(timespec="seconds")
        with self._connect() as db:
            row = db.execute(
                "SELECT 1 FROM hourly_fetches WHERE warehouse=? AND hour_start=? "
                "UNION SELECT 1 FROM operation_rows WHERE warehouse=? AND hour_start=? LIMIT 1",
                (warehouse, hour_key, warehouse, hour_key),
            ).fetchone()
        return row is not None

    def has_daily_backfill(self, warehouse: str, day: date) -> bool:
        with self._connect() as db:
            row = db.execute(
                "SELECT 1 FROM daily_backfills WHERE warehouse=? AND day=? LIMIT 1",
                (warehouse, day.isoformat()),
            ).fetchone()
        return row is not None

    def mark_daily_backfill(self, warehouse: str, day: date, task_id: str = "") -> None:
        with self._connect() as db:
            db.execute(
                "INSERT OR REPLACE INTO daily_backfills(warehouse,day,fetched_at,task_id) VALUES(?,?,?,?)",
                (warehouse, day.isoformat(), datetime.now().isoformat(timespec="seconds"), task_id),
            )

    def loaded_hours(self, warehouse: str, day: date) -> list[datetime]:
        start = datetime.combine(day, dt_time.min).isoformat(timespec="seconds")
        end = (datetime.combine(day, dt_time.min) + timedelta(days=1)).isoformat(timespec="seconds")
        with self._connect() as db:
            rows = db.execute(
                "SELECT hour_start FROM hourly_fetches WHERE warehouse=? AND hour_start>=? AND hour_start<? "
                "UNION SELECT hour_start FROM operation_rows WHERE warehouse=? AND hour_start>=? AND hour_start<?",
                (warehouse, start, end, warehouse, start, end),
            ).fetchall()
        return sorted({datetime.fromisoformat(row[0]) for row in rows}, reverse=True)

    def metrics(
        self,
        warehouse: str,
        range_start: datetime | None = None,
        range_end: datetime | None = None,
    ) -> list[HourMetric]:
        if not warehouse:
            return []
        with self._connect() as db:
            rows = db.execute(
                "SELECT warehouse,task_id,operator_email,operated_at,actual_qty FROM operation_rows WHERE warehouse=?",
                (warehouse,),
            ).fetchall()
        operations = [
            OperationRow(r["warehouse"], r["task_id"], r["operator_email"], datetime.fromisoformat(r["operated_at"]), float(r["actual_qty"]))
            for r in rows
        ]
        return calculate_metrics(operations, range_start, range_end)

    def watchlist(self, warehouse: str) -> list[tuple[str, str | None]]:
        with self._connect() as db:
            rows = db.execute("SELECT ops_id,email FROM watchlist WHERE warehouse=? ORDER BY ops_id", (warehouse,)).fetchall()
        return [(r["ops_id"], r["email"]) for r in rows]

    def set_watchlist(self, warehouse: str, ids_to_emails: dict[str, str | None]) -> None:
        with self._connect() as db:
            db.execute("DELETE FROM watchlist WHERE warehouse=?", (warehouse,))
            db.executemany(
                "INSERT INTO watchlist(warehouse,ops_id,email) VALUES(?,?,?)",
                [(warehouse, ops_id, email) for ops_id, email in sorted(ids_to_emails.items())],
            )

    def clear_watchlist(self, warehouse: str) -> None:
        with self._connect() as db:
            db.execute("DELETE FROM watchlist WHERE warehouse=?", (warehouse,))

    def reminder_handled(self, warehouse: str, key: str) -> bool:
        with self._connect() as db:
            return db.execute("SELECT 1 FROM reminder_state WHERE warehouse=? AND reminder_key=?", (warehouse, key)).fetchone() is not None

    def mark_reminder_handled(self, warehouse: str, key: str) -> None:
        with self._connect() as db:
            db.execute("INSERT OR IGNORE INTO reminder_state VALUES(?,?,?)", (warehouse, key, datetime.now().isoformat(timespec="seconds")))

    def scheduled_run_done(self, warehouse: str, hour_key: str) -> bool:
        with self._connect() as db:
            return db.execute("SELECT 1 FROM scheduled_runs WHERE warehouse=? AND hour_key=?", (warehouse, hour_key)).fetchone() is not None

    def mark_scheduled_run(self, warehouse: str, hour_key: str) -> None:
        with self._connect() as db:
            db.execute("INSERT OR IGNORE INTO scheduled_runs VALUES(?,?)", (warehouse, hour_key))


class WmsWorker(QThread):
    status = Signal(str)
    session_changed = Signal(str, bool)
    job_done = Signal(str, object)

    def __init__(self) -> None:
        super().__init__()
        self.profile_dir = app_data_dir() / "chrome-profile"
        self.jobs: queue.Queue[tuple[str, str, dict]] = queue.Queue()
        self.stop_flag = threading.Event()

    def submit(self, request_id: str, kind: str, payload: dict) -> None:
        self.jobs.put((request_id, kind, payload))

    def stop(self) -> None:
        self.stop_flag.set()

    def run(self) -> None:
        try:
            from playwright.sync_api import sync_playwright

            self.profile_dir.mkdir(parents=True, exist_ok=True)
            with sync_playwright() as playwright:
                context = playwright.chromium.launch_persistent_context(
                    str(self.profile_dir), channel="chrome", headless=False
                )
                page = context.pages[0] if context.pages else context.new_page()
                page.goto(f"{WMS_URL}/v2/reportcenter/reportcenter", wait_until="domcontentloaded", timeout=60_000)
                self.status.emit("Chrome WMS đang mở. Đăng nhập/chọn kho trong cửa sổ đó.")
                last_session: tuple[str, bool] | None = None
                while not self.stop_flag.is_set():
                    try:
                        cookies = context.cookies(WMS_URL)
                        current_whs = next((c["value"] for c in cookies if c["name"] == "wms_setting_whs_v2"), "")
                        has_session = any(c["name"] == "wms_user_skey" and c["value"] for c in cookies)
                        session = (current_whs, bool(current_whs and has_session))
                        if session != last_session:
                            last_session = session
                            self.session_changed.emit(*session)
                        try:
                            request_id, kind, payload = self.jobs.get(timeout=1.5)
                        except queue.Empty:
                            continue
                        try:
                            if kind == "export_hour":
                                result = self._export_hour(context, payload)
                            elif kind == "export_range":
                                result = self._export_range(context, payload)
                            elif kind == "lookup_ops":
                                result = self._lookup_ops(context, payload)
                            else:
                                raise ValueError("Tác vụ WMS không được hỗ trợ.")
                            self.job_done.emit(request_id, {"ok": True, "result": result})
                        except Exception as exc:
                            self.job_done.emit(request_id, {"ok": False, "error": str(exc)})
                    except Exception as exc:
                        self.status.emit(f"WMS: {exc}")
                        time.sleep(2)
                context.close()
        except Exception as exc:
            self.status.emit(f"Không mở được Chrome/WMS: {exc}")

    @staticmethod
    def _json_response(response) -> dict:
        if not response.ok:
            raise RuntimeError(f"WMS trả HTTP {response.status}.")
        try:
            payload = response.json()
        except Exception as exc:
            raise RuntimeError("WMS không trả JSON hợp lệ.") from exc
        if isinstance(payload, dict) and payload.get("retcode") not in (None, 0, "0"):
            raise RuntimeError(f"WMS: {payload.get('message', 'yêu cầu thất bại')} (mã {payload.get('retcode')}).")
        return payload

    def _export_hour(self, context, payload: dict) -> dict:
        warehouse = str(payload["warehouse"]).strip()
        hour = datetime.fromisoformat(payload["hour_start"]).replace(tzinfo=None)
        report_start = datetime.combine(hour.date(), dt_time.min).replace(tzinfo=HCMC)
        report_end = (hour + timedelta(hours=1)).replace(tzinfo=HCMC)
        # Keep the hourly sync aligned with the current Create Time export rule.
        return self._export_report_range(context, warehouse, report_start, report_end)

    def _export_range(self, context, payload: dict) -> dict:
        warehouse = str(payload["warehouse"]).strip()
        start = datetime.fromisoformat(payload["start"]).replace(tzinfo=None)
        end = datetime.fromisoformat(payload["end"]).replace(tzinfo=None)
        if end <= start:
            raise ValueError("Thời điểm Đến cần sau thời điểm Từ.")
        report_start = datetime.combine(start.date(), dt_time.min).replace(tzinfo=HCMC)
        report_end = end.replace(tzinfo=HCMC)
        return self._export_report_range(context, warehouse, report_start, report_end)

    def _export_report_range(self, context, warehouse: str, report_start: datetime, report_end: datetime) -> dict:
        active_warehouse = next((c["value"] for c in context.cookies(WMS_URL) if c["name"] == "wms_setting_whs_v2"), "")
        if active_warehouse and active_warehouse.casefold() != warehouse.casefold():
            raise RuntimeError(f"Kho trong app là {warehouse}, nhưng WMS đang chọn {active_warehouse}. Hãy chọn cùng một kho trong Chrome.")
        # Report Center filters on Create Time; query from midnight on the first
        # selected date so tasks created earlier that day remain available.
        date_from, date_to = int(report_start.timestamp()), int(report_end.timestamp())
        extra_data = {
            "timeRange": 1,
            "module": 4,
            "taskType": 406,
            "date_range_from": date_from,
            "date_range_to": date_to,
        }
        body = {"export_module": 4, "task_type": 406, "extra_data": json.dumps(extra_data, separators=(",", ":"))}
        request = context.request
        headers = {"origin": WMS_URL, "referer": f"{WMS_URL}/v2/reportcenter/reportcenter"}
        cookies = context.cookies(WMS_URL)
        csrf = next((c["value"] for c in cookies if c["name"] == "csrftoken"), "")
        if csrf:
            headers["x-csrftoken"] = csrf
        headers["content-type"] = "application/json;charset=UTF-8"
        created_after = time.time() - 8
        response = request.post(
            f"{WMS_API}/basic/reportcenter/create_export_task",
            data=json.dumps(body, separators=(",", ":")),
            headers=headers,
            timeout=30_000,
        )
        self._json_response(response)

        list_url = f"{WMS_API}/basic/reportcenter/search_export_task?is_myself=1&pageno=1&count=50"
        deadline = time.monotonic() + 240
        task = None
        while time.monotonic() < deadline:
            payload_json = self._json_response(request.get(list_url, headers=headers, timeout=30_000))
            data = payload_json.get("data", {}) if isinstance(payload_json, dict) else {}
            candidates = data.get("list", []) if isinstance(data, dict) else []
            if isinstance(candidates, list):
                ordered = sorted(candidates, key=lambda item: self._epoch(item.get("ctime", item.get("create_time", 0))), reverse=True)
                for candidate in ordered:
                    created = self._epoch(candidate.get("ctime", candidate.get("create_time", 0)))
                    module = str(candidate.get("export_module", candidate.get("module", ""))).casefold()
                    task_type = str(candidate.get("task_type", candidate.get("taskType", ""))).casefold()
                    match_module = not module or module in ("4", "inventory management", "inventory  management")
                    match_type = not task_type or task_type in ("406", "rack transfer order", "rack  transfer  order")
                    if created >= created_after and match_module and match_type:
                        task = candidate
                        break
            if task:
                link = self._download_link(task)
                status = str(task.get("task_status", task.get("status", ""))).casefold()
                progress = str(task.get("processed_percentage", task.get("progress", ""))).replace("%", "")
                is_done = status in ("2", "done", "completed", "success", "finished")
                try:
                    is_done = is_done or float(progress) >= 100
                except (TypeError, ValueError):
                    pass
                if link and is_done:
                    download = request.get(link, timeout=120_000)
                    if not download.ok:
                        raise RuntimeError(f"WMS download trả HTTP {download.status}.")
                    return {"xlsx": download.body(), "task_id": str(task.get("task_id", "")), "warehouse": warehouse}
            time.sleep(4)
        raise TimeoutError("Chưa thấy file Rack Transfer Order hoàn tất sau 4 phút. Hãy xem Report Center trong Chrome.")

    @staticmethod
    def _epoch(value: object) -> float:
        if isinstance(value, (int, float)):
            number = float(value)
            return number / 1000 if number > 100_000_000_000 else number
        try:
            text = str(value).strip()
            if text.isdigit():
                number = float(text)
                return number / 1000 if number > 100_000_000_000 else number
            parsed = datetime.fromisoformat(text.replace("Z", "+00:00"))
            if parsed.tzinfo is None:
                parsed = parsed.replace(tzinfo=HCMC)
            return parsed.timestamp()
        except (ValueError, TypeError):
            return 0

    @staticmethod
    def _download_link(task: dict) -> str:
        for key in ("download_link", "download_url", "file_url", "export_file_url", "url"):
            value = task.get(key)
            if isinstance(value, str) and value.startswith("https://"):
                return value
        return ""

    def _lookup_ops(self, context, payload: dict) -> dict[str, str | None]:
        warehouse = str(payload["warehouse"]).strip()
        active_warehouse = next((c["value"] for c in context.cookies(WMS_URL) if c["name"] == "wms_setting_whs_v2"), "")
        if active_warehouse and active_warehouse.casefold() != warehouse.casefold():
            raise RuntimeError(f"Kho trong app là {warehouse}, nhưng WMS đang chọn {active_warehouse}. Hãy chọn cùng một kho trong Chrome.")
        found: dict[str, str | None] = {}
        headers = {"origin": WMS_URL, "referer": f"{WMS_URL}/"}
        for ops_id in payload["ops_ids"]:
            ops_id = str(ops_id).strip()
            if "@" in ops_id:
                found[ops_id] = ops_id.casefold()
                continue
            response = context.request.post(
                f"{WMS_API}/labor/staff/search_staff_v2",
                data=json.dumps({
                    "wms_user_id_list_str": ops_id,
                    "reporting_warehouse": warehouse,
                    "order_by_ctime": 2,
                    "pageno": 1,
                    "count": 20,
                }, separators=(",", ":")),
                headers={**headers, "content-type": "application/json;charset=UTF-8"},
                timeout=30_000,
            )
            result = self._json_response(response).get("data", {})
            staff = result.get("list", []) if isinstance(result, dict) else []
            email = next((str(person.get("staff_email", "")).strip().casefold() for person in staff if person.get("staff_email")), None)
            found[ops_id] = email
        return found


class VersionWorker(QThread):
    result = Signal(str)

    def run(self) -> None:
        try:
            url = f"https://api.github.com/repos/{REPO}/releases/latest"
            req = urllib.request.Request(url, headers={"Accept": "application/vnd.github+json", "User-Agent": APP_NAME})
            with urllib.request.urlopen(req, timeout=8) as response:
                release = json.loads(response.read().decode("utf-8"))
            latest = str(release.get("tag_name", "")).lstrip("v")
            def version_key(value: str) -> tuple[int, ...]:
                try:
                    return tuple(int(part) for part in value.split(".") if part.isdigit())
                except ValueError:
                    return ()
            if latest and version_key(latest) > version_key(APP_VERSION):
                self.result.emit(f"Có bản mới v{latest}; hãy xem trang Releases trên GitHub.")
        except Exception:
            self.result.emit("")


class WatchlistDialog(QDialog):
    def __init__(self, parent: QWidget, existing: Iterable[tuple[str, str | None]]) -> None:
        super().__init__(parent)
        self.setWindowTitle("Ops trả reverse")
        self.resize(430, 370)
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Nhập Ops ID hoặc email, mỗi dòng một người. Có thể dán nhiều người cùng lúc."))
        self.ids = QPlainTextEdit()
        self.ids.setPlaceholderText("959784\nputter.name@wms-vn-bpo.com")
        self.ids.setPlainText("\n".join(ops_id for ops_id, _ in existing))
        layout.addWidget(self.ids)
        note = QLabel("Ops ID sẽ được tra thành email theo kho đang chọn; email nhập trực tiếp dùng luôn. Bấm Hủy ở nhắc giờ sẽ xóa list cũ và hiện tất cả operator.")
        note.setWordWrap(True)
        layout.addWidget(note)
        buttons = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def ops_ids(self) -> list[str]:
        return list(dict.fromkeys(line.strip() for line in self.ids.toPlainText().splitlines() if line.strip()))


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.store = LocalStore()
        self.worker: WmsWorker | None = None
        self.pending: dict[str, Callable[[dict], None]] = {}
        self.fetching = False
        self.search_fetching = False
        self.search_metrics: list[HourMetric] = []
        self.setWindowTitle("Putter Trouble Shoot Productivity")
        self.resize(1460, 850)
        icon_path = Path(__file__).resolve().parent / "assets" / "tbs-productivity.ico"
        if icon_path.exists():
            self.setWindowIcon(QIcon(str(icon_path)))
        self._build_ui()
        self.refresh_warehouses()
        self.refresh_hourly()
        self.timer = QTimer(self)
        self.timer.timeout.connect(self._clock_tick)
        self.timer.start(20_000)
        self._clock_tick()
        self.version_worker = VersionWorker(self)
        self.version_worker.result.connect(self._version_notice)
        self.version_worker.start()

    def _build_ui(self) -> None:
        root = QWidget()
        root.setObjectName("root")
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)
        sidebar = QVBoxLayout()
        sidebar.setContentsMargins(18, 20, 14, 18)
        brand = QLabel("▣  TBS\n     Productivity")
        brand.setObjectName("brand")
        sidebar.addWidget(brand)
        sidebar.addSpacing(24)
        self.nav_hour = QPushButton("◷   Theo giờ")
        self.nav_search = QPushButton("⌕   Tra cứu Putter")
        for button in (self.nav_hour, self.nav_search):
            button.setCheckable(True)
            button.setObjectName("nav")
            sidebar.addWidget(button)
        sidebar.addStretch(1)
        sidebar.addWidget(QLabel("Lịch sử lưu trên máy này"))
        sidebar_widget = QWidget()
        sidebar_widget.setObjectName("sidebar")
        sidebar_widget.setLayout(sidebar)
        sidebar_widget.setFixedWidth(205)
        outer.addWidget(sidebar_widget)

        content = QVBoxLayout()
        content.setContentsMargins(22, 18, 22, 18)
        content.setSpacing(12)
        heading = QHBoxLayout()
        titles = QVBoxLayout()
        title = QLabel("Putter productivity")
        title.setObjectName("title")
        subtitle = QLabel("Trouble Shoot · Productivity theo Last Operate Time")
        subtitle.setObjectName("subtitle")
        titles.addWidget(title)
        titles.addWidget(subtitle)
        heading.addLayout(titles)
        heading.addStretch(1)
        self.status = QLabel("WMS chưa kết nối")
        self.status.setObjectName("status")
        heading.addWidget(self.status)
        content.addLayout(heading)

        toolbar = QHBoxLayout()
        toolbar.addWidget(QLabel("Kho"))
        self.warehouse = QComboBox()
        self.warehouse.setEditable(True)
        self.warehouse.setMinimumWidth(105)
        self.warehouse.currentTextChanged.connect(self.refresh_hourly)
        self.warehouse.currentTextChanged.connect(self.refresh_search_if_ready)
        toolbar.addWidget(self.warehouse)
        self.connect_button = QPushButton("Đăng nhập WMS")
        self.connect_button.setObjectName("primary")
        self.connect_button.clicked.connect(self.open_wms)
        toolbar.addWidget(self.connect_button)
        self.fetch_button = QPushButton("Kéo giờ trước")
        self.fetch_button.clicked.connect(lambda: self.fetch_previous_hour(manual=True))
        toolbar.addWidget(self.fetch_button)
        self.watch_button = QPushButton("Ops trả reverse")
        self.watch_button.clicked.connect(self.edit_watchlist)
        toolbar.addWidget(self.watch_button)
        self.import_button = QPushButton("Import Excel")
        self.import_button.clicked.connect(self.import_report)
        toolbar.addWidget(self.import_button)
        toolbar.addStretch(1)
        content.addLayout(toolbar)

        self.tabs = QTabWidget()
        self.hour_tab = QWidget()
        self.search_tab = QWidget()
        self.tabs.addTab(self.hour_tab, "Tracking theo giờ")
        self.tabs.addTab(self.search_tab, "Tìm Putter / khoảng thời gian")
        self.tabs.currentChanged.connect(self._tab_changed)
        self._build_hour_tab()
        self._build_search_tab()
        content.addWidget(self.tabs, 1)
        outer.addLayout(content, 1)
        self.setCentralWidget(root)
        self.setStyleSheet(self._stylesheet())
        self.nav_hour.clicked.connect(lambda: self.tabs.setCurrentIndex(0))
        self.nav_search.clicked.connect(lambda: self.tabs.setCurrentIndex(1))
        self.nav_hour.setChecked(True)

    def _build_hour_tab(self) -> None:
        layout = QVBoxLayout(self.hour_tab)
        row = QHBoxLayout()
        row.addWidget(QLabel("Ngày"))
        self.day = QDateEdit(QDate.currentDate())
        self.day.setCalendarPopup(True)
        self.day.dateChanged.connect(self.refresh_hourly)
        row.addWidget(self.day)
        row.addWidget(QLabel("Khung giờ"))
        self.hour_filter = QComboBox()
        self.hour_filter.addItem("Tất cả giờ có dữ liệu", None)
        self.hour_filter.currentIndexChanged.connect(self.refresh_hourly)
        row.addWidget(self.hour_filter)
        row.addStretch(1)
        self.watch_hint = QLabel("Mặc định: tất cả operator")
        self.watch_hint.setObjectName("hint")
        row.addWidget(self.watch_hint)
        layout.addLayout(row)
        caption = QLabel("Mỗi ô là Items/giờ = Actual Qty của giờ ÷ Working Hour trong giờ. Dấu —: không có đủ mốc thời gian.")
        caption.setObjectName("card")
        caption.setWordWrap(True)
        layout.addWidget(caption)
        self.hour_table = QTableWidget()
        self.hour_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.hour_table.setColumnCount(25)
        self.hour_table.setHorizontalHeaderLabels(["Putter"] + [f"{hour:02d}:00" for hour in range(23, -1, -1)])
        self.hour_table.verticalHeader().setVisible(False)
        self.hour_table.setAlternatingRowColors(True)
        self.hour_table.setHorizontalScrollMode(QTableWidget.ScrollPerPixel)
        self.hour_table.horizontalHeader().setDefaultSectionSize(84)
        self.hour_table.setColumnWidth(0, 270)
        self.hour_table.cellClicked.connect(self._copy_email_from_cell)
        layout.addWidget(self.hour_table, 1)

    def _build_search_tab(self) -> None:
        layout = QVBoxLayout(self.search_tab)
        controls = QHBoxLayout()
        controls.addWidget(QLabel("Từ"))
        self.search_start = QDateEdit(QDate.currentDate().addDays(-1))
        self.search_start.setCalendarPopup(True)
        self.search_start.setDisplayFormat("dd/MM/yyyy")
        self.search_start.setMinimumWidth(125)
        controls.addWidget(self.search_start)
        self.search_start_hour = QComboBox()
        self.search_start_hour.addItems([f"{hour:02d}:00" for hour in range(24)])
        self.search_start_hour.setCurrentIndex(QDateTime.currentDateTime().time().hour())
        self.search_start_hour.setFixedWidth(78)
        self.search_start_hour.setToolTip("Giờ bắt đầu")
        controls.addWidget(self.search_start_hour)
        controls.addWidget(QLabel("Đến"))
        self.search_end = QDateEdit(QDate.currentDate())
        self.search_end.setCalendarPopup(True)
        self.search_end.setDisplayFormat("dd/MM/yyyy")
        self.search_end.setMinimumWidth(125)
        controls.addWidget(self.search_end)
        self.search_end_hour = QComboBox()
        self.search_end_hour.addItems([f"{hour:02d}:00" for hour in range(24)])
        self.search_end_hour.setCurrentIndex(QDateTime.currentDateTime().time().hour())
        self.search_end_hour.setFixedWidth(78)
        self.search_end_hour.setToolTip("Chọn giờ cuối; giờ đã chọn được tính trọn vẹn")
        controls.addWidget(self.search_end_hour)
        layout.addLayout(controls)
        ids_row = QHBoxLayout()
        ids_row.addWidget(QLabel("Ops ID / email (ngăn cách bằng dấu phẩy)"))
        self.search_ids = QLineEdit()
        self.search_ids.setPlaceholderText("Để trống để xem tất cả operator")
        ids_row.addWidget(self.search_ids, 1)
        self.search_button = QPushButton("Search")
        self.search_button.setObjectName("primary")
        self.search_button.clicked.connect(self.run_search)
        ids_row.addWidget(self.search_button)
        layout.addLayout(ids_row)
        self.search_summary = QLabel("Chọn khoảng thời gian và bấm Search.")
        self.search_summary.setObjectName("card")
        self.search_summary.setWordWrap(True)
        layout.addWidget(self.search_summary)
        view_controls = QHBoxLayout()
        view_controls.addWidget(QLabel("Hiển thị"))
        self.search_view = QComboBox()
        self.search_view.addItem("Trung bình", "average")
        self.search_view.addItem("Từng giờ", "hourly")
        self.search_view.setMinimumWidth(135)
        self.search_view.setToolTip("Trung bình cho toàn bộ giai đoạn đã chọn; Từng giờ hiển thị riêng từng khung giờ.")
        self.search_view.currentIndexChanged.connect(self._render_search_results)
        view_controls.addWidget(self.search_view)
        view_controls.addStretch(1)
        layout.addLayout(view_controls)
        self.results_table = QTableWidget()
        self.results_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.results_table.setColumnCount(5)
        self.results_table.setHorizontalHeaderLabels(["Putter", "Phạm vi", "Items", "Working Hour", "Productivity (Items/giờ)"])
        self.results_table.verticalHeader().setVisible(False)
        self.results_table.verticalHeader().setDefaultSectionSize(38)
        self.results_table.horizontalHeader().setStretchLastSection(True)
        self.results_table.setVerticalScrollMode(QTableWidget.ScrollPerPixel)
        self.results_table.setMinimumHeight(240)
        self.results_table.setMaximumHeight(255)
        self.results_table.cellClicked.connect(self._copy_email_from_cell)
        layout.addWidget(self.results_table, 1)

    @staticmethod
    def _stylesheet() -> str:
        return """
        QWidget { color:#E7EDF8; font:12px 'Segoe UI'; }
        QWidget#root { background:#0D1426; }
        QLabel { color:#E7EDF8; background:transparent; }
        QWidget#sidebar { background:#081022; border-right:1px solid #263653; }
        QLabel#brand { color:#F7F9FD; font-size:19px; font-weight:700; }
        QLabel#title { color:#F7F9FD; font-size:22px; font-weight:700; }
        QLabel#subtitle { color:#9DABC2; font-size:12px; }
        QLabel#status { background:#14213A; color:#A8D7C2; border:1px solid #29425B; border-radius:8px; padding:8px 12px; }
        QLabel#hint { color:#AFC0D9; }
        QLabel#card { background:#121D34; border:1px solid #293C5A; border-radius:8px; padding:10px; color:#C2CDE0; }
        QPushButton { background:#192743; color:#E9EFF9; border:1px solid #2A3D5A; border-radius:6px; padding:8px 12px; }
        QPushButton:hover { border-color:#F49A32; }
        QPushButton:disabled { color:#A7B3C7; background:#172238; }
        QPushButton#primary { background:#F17818; color:#FFFFFF; border:0; font-weight:700; }
        QPushButton#connected { background:#207754; color:#FFFFFF; border:0; font-weight:700; }
        QPushButton#nav { text-align:left; padding:12px; border:0; background:transparent; }
        QPushButton#nav:checked { background:#164B8E; border-radius:8px; color:#FFFFFF; }
        QComboBox,QDateEdit,QLineEdit,QPlainTextEdit { background:#121D34; color:#E8EEF8; border:1px solid #2B3D59; border-radius:5px; padding:7px; selection-background-color:#164B8E; selection-color:#FFFFFF; }
        QComboBox:disabled,QDateEdit:disabled,QLineEdit:disabled,QPlainTextEdit:disabled { color:#A7B3C7; }
        QComboBox QAbstractItemView { background:#121D34; color:#E8EEF8; selection-background-color:#164B8E; selection-color:#FFFFFF; border:1px solid #2B3D59; }
        QCalendarWidget QWidget { background:#121D34; color:#E8EEF8; }
        QCalendarWidget QToolButton { background:#192743; color:#E8EEF8; border:0; padding:5px; }
        QCalendarWidget QMenu { background:#121D34; color:#E8EEF8; }
        QCalendarWidget QAbstractItemView { background:#111B30; color:#E7EDF8; selection-background-color:#164B8E; selection-color:#FFFFFF; }
        QTabWidget::pane { border:1px solid #2A3B57; border-radius:6px; }
        QTabBar::tab { background:#14213A; color:#AFC0D9; padding:9px 14px; margin-right:3px; }
        QTabBar::tab:selected { color:#FFFFFF; background:#1D3761; border-bottom:2px solid #F49A32; }
        QAbstractItemView { background:#111B30; color:#E7EDF8; selection-background-color:#164B8E; selection-color:#FFFFFF; }
        QTableWidget { background:#111B30; color:#E7EDF8; alternate-background-color:#15213A; gridline-color:#293A56; border:1px solid #293A56; selection-background-color:#164B8E; selection-color:#FFFFFF; }
        QHeaderView::section { background:#1A2A47; color:#E0E7F2; border:0; border-right:1px solid #2B3B57; border-bottom:1px solid #2B3B57; padding:8px 5px; font-weight:600; }
        QTableWidget::item { color:#E7EDF8; padding:5px; }
        QTableWidget::item:selected { background:#164B8E; color:#FFFFFF; }
        QMenu { background:#121D34; color:#E8EEF8; border:1px solid #2B3D59; }
        QMenu::item:selected { background:#164B8E; color:#FFFFFF; }
        QToolTip { background:#192743; color:#FFFFFF; border:1px solid #405575; padding:4px; }
        QDialog,QMessageBox { background:#0D1426; color:#E7EDF8; }
        """

    @staticmethod
    def _configure_palette(app: QApplication) -> None:
        palette = QPalette()
        palette.setColor(QPalette.ColorRole.Window, QColor("#0D1426"))
        palette.setColor(QPalette.ColorRole.WindowText, QColor("#E7EDF8"))
        palette.setColor(QPalette.ColorRole.Base, QColor("#111B30"))
        palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#15213A"))
        palette.setColor(QPalette.ColorRole.Text, QColor("#E7EDF8"))
        palette.setColor(QPalette.ColorRole.Button, QColor("#192743"))
        palette.setColor(QPalette.ColorRole.ButtonText, QColor("#E9EFF9"))
        palette.setColor(QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
        palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#192743"))
        palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#FFFFFF"))
        palette.setColor(QPalette.ColorRole.Highlight, QColor("#164B8E"))
        palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, QColor("#A7B3C7"))
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, QColor("#A7B3C7"))
        palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, QColor("#A7B3C7"))
        app.setPalette(palette)

    def _tab_changed(self, index: int) -> None:
        self.nav_hour.setChecked(index == 0)
        self.nav_search.setChecked(index == 1)

    def selected_warehouse(self) -> str:
        return self.warehouse.currentText().strip().upper()

    def refresh_warehouses(self) -> None:
        current = self.selected_warehouse()
        values = self.store.warehouses()
        self.warehouse.blockSignals(True)
        self.warehouse.clear()
        self.warehouse.addItems(values)
        if current:
            self.warehouse.setCurrentText(current)
        elif values:
            self.warehouse.setCurrentText(values[0])
        self.warehouse.blockSignals(False)

    def _active_filter(self, warehouse: str) -> set[str] | None:
        rows = self.store.watchlist(warehouse)
        if not rows:
            return None
        emails = {email.casefold() for _, email in rows if email}
        return emails if len(emails) == len(rows) else None

    def refresh_hourly(self, *_args) -> None:
        warehouse = self.selected_warehouse()
        selected_date = self.day.date().toPython()
        metrics = [m for m in self.store.metrics(warehouse) if m.hour_start.date() == selected_date]
        available_hours = [hour.hour for hour in self.store.loaded_hours(warehouse, selected_date)]
        available_hours = sorted(set(available_hours) | {m.hour_start.hour for m in metrics}, reverse=True)
        selected_hour = self.hour_filter.currentData()
        self.hour_filter.blockSignals(True)
        self.hour_filter.clear()
        self.hour_filter.addItem("Tất cả giờ có dữ liệu", None)
        for hour in available_hours:
            self.hour_filter.addItem(f"{hour:02d}:00", hour)
        if selected_hour in available_hours:
            self.hour_filter.setCurrentIndex(self.hour_filter.findData(selected_hour))
        self.hour_filter.blockSignals(False)
        selected_hour = self.hour_filter.currentData()
        visible_hours = [selected_hour] if selected_hour is not None else available_hours
        email_filter = self._active_filter(warehouse)
        if email_filter is not None:
            metrics = [m for m in metrics if m.operator_email.casefold() in email_filter]
        watchlist = self.store.watchlist(warehouse) if warehouse else []
        if watchlist and email_filter is None:
            self.watch_hint.setText("Ops ID chưa map được email · đang hiện tất cả operator")
        elif watchlist:
            self.watch_hint.setText(f"Đang lọc {len(email_filter or ())} Putter theo Ops ID")
        else:
            self.watch_hint.setText("Mặc định: tất cả operator")
        # Build an independent hour map for each operator. A nested comprehension
        # over all metrics here would copy the same last operator's hour values
        # into every row of the table.
        by_operator: dict[str, dict[int, HourMetric]] = defaultdict(dict)
        for metric in metrics:
            if metric.hour_start.hour in visible_hours:
                by_operator[metric.operator_email][metric.hour_start.hour] = metric
        operators = sorted(by_operator, key=lambda op: (-sum(m.actual_qty for m in by_operator[op].values()), op.casefold()))
        self.hour_table.setColumnCount(1 + len(visible_hours))
        self.hour_table.setHorizontalHeaderLabels(["Putter"] + [f"{hour:02d}:00" for hour in visible_hours])
        self.hour_table.setRowCount(len(operators) + 1)
        total_item = QTableWidgetItem("Total")
        total_item.setForeground(QColor("#F6A344"))
        total_item.setFont(QFont("Segoe UI", 9, QFont.Bold))
        self.hour_table.setItem(0, 0, total_item)
        for col, hour in enumerate(visible_hours, 1):
            hour_metrics = [by_operator[op].get(hour) for op in operators]
            items = sum(m.actual_qty for m in hour_metrics if m)
            seconds = sum(m.active_seconds for m in hour_metrics if m)
            value = items / (seconds / 3600) if seconds else None
            self._put(self.hour_table, 0, col, self._rate(value), center=True, accent=True)
        for row_index, operator in enumerate(operators, 1):
            self._put(self.hour_table, row_index, 0, operator)
            for col, hour in enumerate(visible_hours, 1):
                metric = by_operator[operator].get(hour)
                self._put(self.hour_table, row_index, col, self._rate(metric.rate) if metric else "—", center=True)
        self.hour_table.resizeRowsToContents()

    def run_search(self) -> None:
        if self.search_fetching:
            return
        warehouse = self.selected_warehouse()
        if not warehouse:
            QMessageBox.information(self, "Chọn kho", "Chọn kho WMS trước khi tra cứu.")
            return
        start, end = self._search_bounds()
        if end <= start:
            QMessageBox.information(self, "Khoảng thời gian", "Thời điểm Đến cần sau thời điểm Từ.")
            return
        raw_ids = [part.strip() for part in self.search_ids.text().split(",") if part.strip()]
        if raw_ids and any("@" not in value for value in raw_ids):
            self.search_summary.setText("Đang tra Ops ID thành email trong WMS...")
            self._lookup_ids(raw_ids, warehouse, lambda mapping: self._search_with_missing_data(warehouse, start, end, mapping))
        else:
            mapping = {value: value.casefold() for value in raw_ids}
            self._search_with_missing_data(warehouse, start, end, mapping)

    def _search_with_missing_data(self, warehouse: str, start: datetime, end: datetime, mapping: dict[str, str | None]) -> None:
        if self.search_fetching:
            return
        missing_hours: list[datetime] = []
        hour = start
        while hour < end:
            if not self.store.has_hour(warehouse, hour):
                missing_hours.append(hour)
            hour += timedelta(hours=1)
        if not missing_hours:
            self._finish_search(warehouse, start, end, mapping)
            return
        if not self.worker or not self.worker.isRunning():
            QMessageBox.information(
                self,
                "WMS chưa kết nối",
                f"Khoảng tìm có {len(missing_hours)} khung giờ chưa tải. Bấm Đăng nhập WMS rồi Search lại để kéo raw.",
            )
            return
        self._request_search_export(warehouse, start, end, mapping, missing_hours)

    def _request_search_export(
        self,
        warehouse: str,
        start: datetime,
        end: datetime,
        mapping: dict[str, str | None],
        missing_hours: list[datetime],
    ) -> None:
        self.search_fetching = True
        self.search_button.setEnabled(False)
        self.search_button.setText("Đang tải raw…")
        self.search_summary.setText(f"Đang kéo raw từ WMS cho {len(missing_hours)} khung giờ chưa có dữ liệu...")
        self.status.setText(f"Đang tải raw {start:%d/%m %H}:00–{end:%d/%m %H}:00 từ WMS để tra cứu…")
        request_id = str(uuid.uuid4())
        self.pending[request_id] = lambda result: self._search_export_done(
            result, warehouse, start, end, mapping, missing_hours
        )
        self.worker.submit(
            request_id,
            "export_range",
            {
                "warehouse": warehouse,
                "start": start.isoformat(timespec="seconds"),
                "end": end.isoformat(timespec="seconds"),
            },
        )

    def _search_export_done(
        self,
        result: dict,
        warehouse: str,
        start: datetime,
        end: datetime,
        mapping: dict[str, str | None],
        missing_hours: list[datetime],
    ) -> None:
        self.search_fetching = False
        self.search_button.setEnabled(True)
        self.search_button.setText("Search")
        if not result.get("ok"):
            self.search_summary.setText("Không tải được raw từ WMS; chưa cập nhật kết quả tra cứu.")
            self._show_worker_error(result)
            return
        try:
            rows = parse_report(io.BytesIO(result["result"]["xlsx"]))
            missing_hour_keys = {_hour_start(hour) for hour in missing_hours}
            matching = [
                row for row in rows
                if row.warehouse.casefold() == warehouse.casefold()
                and start <= row.operated_at < end
                and _hour_start(row.operated_at) in missing_hour_keys
            ]
            self.store.replace_report_rows(
                matching,
                [(warehouse, hour) for hour in missing_hours],
                task_id=str(result["result"].get("task_id", "")),
            )
            self.refresh_hourly()
            self.status.setText(f"Đã tải raw cho {len(missing_hours)} khung giờ chưa có · {len(matching)} dòng")
            self._finish_search(warehouse, start, end, mapping)
        except Exception as exc:
            self.search_summary.setText("Không đọc được raw vừa tải; chưa cập nhật kết quả tra cứu.")
            self.status.setText("Không đọc được raw vừa tải")
            QMessageBox.critical(self, "Không đọc được report", str(exc))

    def _search_bounds(self) -> tuple[datetime, datetime]:
        start = datetime.combine(self.search_start.date().toPython(), dt_time(hour=self.search_start_hour.currentIndex()))
        end = datetime.combine(self.search_end.date().toPython(), dt_time(hour=self.search_end_hour.currentIndex())) + timedelta(hours=1)
        return start, end

    def _finish_search(self, warehouse: str, start: datetime, end: datetime, mapping: dict[str, str | None]) -> None:
        wanted = {email.casefold() for email in mapping.values() if email}
        metrics = [
            m for m in self.store.metrics(warehouse, start, end)
            if m.hour_start < end and m.hour_start + timedelta(hours=1) > start
            and (not mapping or m.operator_email.casefold() in wanted)
        ]
        self.search_metrics = metrics
        grouped: dict[str, list[HourMetric]] = defaultdict(list)
        for metric in metrics:
            grouped[metric.operator_email].append(metric)
        self._render_search_results()
        unknown = [ops_id for ops_id, email in mapping.items() if not email]
        prefix = f"Không map được: {', '.join(unknown)} · " if unknown else ""
        total_items = sum(m.actual_qty for m in metrics)
        total_seconds = sum(m.active_seconds for m in metrics)
        overall = total_items / (total_seconds / 3600) if total_seconds else None
        self.search_summary.setText(
            f"{prefix}{len(grouped)} Putter · {self._qty(total_items)} Items · Working Hour: {self._duration(total_seconds)} · "
            f"Tổng Productivity: {self._rate(overall)} Items/giờ. Khoảng {start:%d/%m/%Y %H:%M} – {end:%d/%m/%Y %H:%M}."
        )

    def _render_search_results(self, *_args) -> None:
        grouped: dict[str, list[HourMetric]] = defaultdict(list)
        for metric in self.search_metrics:
            grouped[metric.operator_email].append(metric)
        output_rows: list[tuple[str, str, float, int, float | None, bool]] = []
        show_average = self.search_view.currentData() == "average"
        for operator in sorted(grouped, key=str.casefold):
            values = grouped[operator]
            if show_average:
                items = sum(m.actual_qty for m in values)
                seconds = sum(m.active_seconds for m in values)
                rate = items / (seconds / 3600) if seconds else None
                output_rows.append((operator, "Trung bình giai đoạn", items, seconds, rate, True))
            else:
                for metric in sorted(values, key=lambda m: m.hour_start):
                    output_rows.append((operator, metric.hour_start.strftime("%d/%m %H:00"), metric.actual_qty, metric.active_seconds, metric.rate, False))
        self.results_table.setRowCount(len(output_rows))
        for row_index, (operator, period, items, seconds, rate, is_total) in enumerate(output_rows):
            name_item = QTableWidgetItem(operator)
            name_item.setForeground(QColor("#E7EDF8"))
            if is_total:
                name_item.setForeground(QColor("#F6A344"))
                name_item.setFont(QFont("Segoe UI", 9, QFont.Bold))
            self.results_table.setItem(row_index, 0, name_item)
            self._put(self.results_table, row_index, 1, period)
            self._put(self.results_table, row_index, 2, self._qty(items), center=True)
            self._put(self.results_table, row_index, 3, self._duration(seconds), center=True)
            self._put(self.results_table, row_index, 4, self._rate(rate), center=True, accent=True)
        self.results_table.resizeRowsToContents()

    def refresh_search_if_ready(self, *_args) -> None:
        if self.tabs.currentIndex() == 1 and self.results_table.rowCount():
            self.run_search()

    def _copy_email_from_cell(self, row: int, column: int) -> None:
        table = self.sender()
        if column != 0 or not isinstance(table, QTableWidget):
            return
        item = table.item(row, column)
        if not item:
            return
        email = item.text().strip()
        if "@" not in email:
            return
        QApplication.clipboard().setText(email)
        self.status.setText(f"Đã copy {email}")

    def edit_watchlist(self) -> None:
        warehouse = self.selected_warehouse()
        if not warehouse:
            QMessageBox.information(self, "Chọn kho", "Chọn kho trước khi nhập Ops ID.")
            return
        dialog = WatchlistDialog(self, self.store.watchlist(warehouse))
        if dialog.exec() == QDialog.Accepted:
            ids = dialog.ops_ids()
            if not ids:
                self.store.clear_watchlist(warehouse)
                self.refresh_hourly()
                return
            if all("@" in value for value in ids):
                self._save_watchlist(warehouse, {value: value.casefold() for value in ids})
                return
            self.status.setText("Đang tra Ops ID...")
            self._lookup_ids(ids, warehouse, lambda mapping: self._save_watchlist(warehouse, mapping))

    def _lookup_ids(self, ops_ids: list[str], warehouse: str, callback: Callable[[dict], None]) -> None:
        direct = {ops_id: ops_id.casefold() for ops_id in ops_ids if "@" in ops_id}
        need_lookup = [ops_id for ops_id in ops_ids if "@" not in ops_id]
        if not need_lookup:
            callback(direct)
            return
        if not self.worker or not self.worker.isRunning():
            QMessageBox.information(self, "WMS chưa kết nối", "Bấm Đăng nhập WMS, đăng nhập/chọn kho rồi thử lại.")
            return
        request_id = str(uuid.uuid4())
        def complete(result: dict) -> None:
            if not result.get("ok"):
                self._show_worker_error(result)
                return
            callback({**direct, **result.get("result", {})})
        self.pending[request_id] = complete
        self.worker.submit(request_id, "lookup_ops", {"warehouse": warehouse, "ops_ids": need_lookup})

    def _save_watchlist(self, warehouse: str, mapping: dict[str, str | None]) -> None:
        self.store.set_watchlist(warehouse, mapping)
        mapped = sum(1 for email in mapping.values() if email)
        self.status.setText(f"Đã map {mapped}/{len(mapping)} Ops ID")
        self.refresh_hourly()
        if self.tabs.currentIndex() == 1:
            self.run_search()

    def import_report(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Chọn WMS Rack Transfer Order report", "", "Excel files (*.xlsx)")
        if not path:
            return
        try:
            rows = parse_report(path)
            hours, warehouses = self.store.replace_report_rows(rows)
            self.refresh_warehouses()
            if len(warehouses) == 1:
                self.warehouse.setCurrentText(next(iter(warehouses)))
            self.refresh_hourly()
            QMessageBox.information(self, "Đã nạp report", f"Đọc {len(rows)} dòng · cập nhật {hours} khung giờ · kho {', '.join(sorted(warehouses)) or '—'}")
        except Exception as exc:
            QMessageBox.critical(self, "Không đọc được report", str(exc))

    def open_wms(self) -> None:
        if self.worker and self.worker.isRunning():
            self.status.setText("Chrome WMS đang mở; đăng nhập và chọn kho trong cửa sổ Chrome.")
            return
        self.worker = WmsWorker()
        self.worker.status.connect(self.status.setText)
        self.connect_button.setText("Đang mở WMS…")
        self.worker.session_changed.connect(self._on_wms_session)
        self.worker.job_done.connect(self._job_done)
        self.worker.start()

    def _on_wms_session(self, warehouse: str, logged_in: bool) -> None:
        self.connect_button.setText("Đã đăng nhập" if logged_in else "Đăng nhập WMS")
        self.connect_button.setObjectName("connected" if logged_in else "primary")
        self.connect_button.style().unpolish(self.connect_button)
        self.connect_button.style().polish(self.connect_button)
        if warehouse:
            self.warehouse.setCurrentText(warehouse)
        if logged_in:
            self.status.setText(f"Đã đăng nhập WMS · kho {warehouse}")
            self._enqueue_missing_hours(warehouse)
        else:
            self.status.setText("Chrome WMS đang mở · đăng nhập rồi chọn kho")

    def fetch_previous_hour(self, manual: bool) -> None:
        warehouse = self.selected_warehouse()
        if not warehouse:
            QMessageBox.information(self, "Chọn kho", "Chọn kho WMS trước khi kéo report.")
            return
        if not self.worker or not self.worker.isRunning():
            QMessageBox.information(self, "WMS chưa kết nối", "Bấm Đăng nhập WMS, đăng nhập và chọn kho trước.")
            return
        now = datetime.now(HCMC)
        target = (now.replace(minute=0, second=0, microsecond=0) - timedelta(hours=1)).replace(tzinfo=None)
        self._request_export(warehouse, target, source="manual")

    def _enqueue_missing_hours(self, warehouse: str) -> None:
        if not self.worker or not self.worker.isRunning():
            return
        now = datetime.now(HCMC).replace(tzinfo=None)
        first = datetime.combine(now.date(), dt_time.min)
        last = _hour_start(now) - timedelta(hours=1)
        if last < first:
            return
        if not self.store.has_daily_backfill(warehouse, now.date()):
            self.status.setText("Đang đồng bộ lại dữ liệu từ 00:00 để rà theo Last Operate Time…")
            self._request_export(warehouse, last, source="backfill")
        elif not self.store.has_hour(warehouse, last):
            self._request_export(warehouse, last, source="scheduled")

    def _request_export(self, warehouse: str, hour_start: datetime, source: str = "manual") -> None:
        if self.fetching:
            return
        self.fetching = True
        self.fetch_button.setEnabled(False)
        self.status.setText(f"Đang export {hour_start:%d/%m %H}:00–{(hour_start + timedelta(hours=1)):%H}:00…")
        request_id = str(uuid.uuid4())
        self.pending[request_id] = lambda result: self._export_done(result, warehouse, hour_start, source)
        self.worker.submit(request_id, "export_hour", {"warehouse": warehouse, "hour_start": hour_start.isoformat(timespec="seconds")})

    def _export_done(self, result: dict, warehouse: str, hour_start: datetime, source: str = "manual") -> None:
        self.fetching = False
        self.fetch_button.setEnabled(True)
        if not result.get("ok"):
            self._show_worker_error(result)
            return
        try:
            rows = parse_report(io.BytesIO(result["result"]["xlsx"]))
            report_end = hour_start + timedelta(hours=1)
            if source == "backfill":
                report_start = datetime.combine(hour_start.date(), dt_time.min)
                matching = [
                    row for row in rows
                    if row.warehouse.casefold() == warehouse.casefold()
                    and report_start <= row.operated_at < report_end
                ]
                replace_hours = []
                hour = report_start
                while hour <= hour_start:
                    replace_hours.append((warehouse, hour))
                    hour += timedelta(hours=1)
            else:
                matching = [
                    row for row in rows
                    if row.warehouse.casefold() == warehouse.casefold()
                    and _hour_start(row.operated_at) == hour_start
                ]
                replace_hours = [(warehouse, hour_start)]
            self.store.replace_report_rows(
                matching,
                replace_hours,
                task_id=str(result["result"].get("task_id", "")),
            )
            if source == "backfill":
                self.store.mark_daily_backfill(warehouse, hour_start.date(), str(result["result"].get("task_id", "")))
            self.refresh_hourly()
            if source == "backfill":
                self.status.setText(f"Đã đồng bộ dữ liệu từ 00:00 đến {report_end:%H}:00 · {len(matching)} dòng")
            else:
                self.status.setText(f"Đã lưu {hour_start:%d/%m %H}:00 · {len(matching)} dòng · {result['result'].get('task_id') or 'Report Center'}")
            if self.tabs.currentIndex() == 1:
                self.run_search()
        except Exception as exc:
            self.status.setText("Không đọc được report vừa tải")
            QMessageBox.critical(self, "Không đọc được report", str(exc))

    def _job_done(self, request_id: str, result: dict) -> None:
        callback = self.pending.pop(request_id, None)
        if callback:
            callback(result)

    def _show_worker_error(self, result: dict) -> None:
        self.status.setText("WMS request thất bại")
        QMessageBox.warning(self, "WMS request", result.get("error", "Không thể hoàn tất yêu cầu."))

    def _clock_tick(self) -> None:
        now = datetime.now(HCMC)
        self._check_reminders(now)
        if now.minute == 5 and now.second < 25:
            warehouse = self.selected_warehouse()
            if warehouse and self.worker and self.worker.isRunning():
                self._enqueue_missing_hours(warehouse)

    def _check_reminders(self, now: datetime) -> None:
        warehouse = self.selected_warehouse()
        if not warehouse:
            return
        for hour in REMINDER_HOURS:
            scheduled = now.replace(hour=hour, minute=0, second=0, microsecond=0)
            if now < scheduled:
                continue
            key = scheduled.strftime("%Y-%m-%d-%H")
            if self.store.reminder_handled(warehouse, key):
                continue
            self.store.mark_reminder_handled(warehouse, key)
            if now < scheduled + timedelta(minutes=2):
                dialog = WatchlistDialog(self, self.store.watchlist(warehouse))
                dialog.setWindowTitle(f"Ops trả reverse · nhắc {hour:02d}:00")
                if dialog.exec() == QDialog.Accepted:
                    ids = dialog.ops_ids()
                    if ids and self.worker and self.worker.isRunning():
                        self._lookup_ids(ids, warehouse, lambda mapping: self._save_watchlist(warehouse, mapping))
                    elif ids:
                        self.store.set_watchlist(warehouse, {ops_id: ops_id.casefold() if "@" in ops_id else None for ops_id in ids})
                    else:
                        self.store.clear_watchlist(warehouse)
                else:
                    self.store.clear_watchlist(warehouse)
            else:
                self.store.clear_watchlist(warehouse)
            self.refresh_hourly()

    def _version_notice(self, message: str) -> None:
        if message:
            self.status.setText(message)

    @staticmethod
    def _qty(value: float) -> str:
        return str(int(value)) if float(value).is_integer() else f"{value:g}"

    @staticmethod
    def _rate(value: float | None) -> str:
        return "—" if value is None else f"{value:,.1f}"

    @staticmethod
    def _duration(seconds: int) -> str:
        if seconds <= 0:
            return "—"
        minutes = seconds // 60
        return f"{minutes // 60}h {minutes % 60}m" if minutes >= 60 else f"{minutes}m"

    @staticmethod
    def _put(table: QTableWidget, row: int, column: int, text: str, center: bool = False, accent: bool = False) -> None:
        item = QTableWidgetItem(text)
        item.setForeground(QColor("#E7EDF8"))
        if center:
            item.setTextAlignment(Qt.AlignCenter)
        if accent:
            item.setForeground(QColor("#FFAF54"))
        table.setItem(row, column, item)

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt method name
        if self.worker and self.worker.isRunning():
            self.worker.stop()
            self.worker.wait(5000)
        event.accept()


def main() -> int:
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    MainWindow._configure_palette(app)
    app.setStyleSheet(MainWindow._stylesheet())
    app.setApplicationName(APP_NAME)
    app.setOrganizationName("TBS")
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
