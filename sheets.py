"""Publish payment requests to Google Sheets: one tab per department plus a Summary tab."""
from __future__ import annotations

import threading
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

from config import DEPARTMENTS, dept_title
from excel_io import Row

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SUMMARY = "Summary"
DEPT_HEADER = ["Date", "Supplier", "Amount (USD)", "Comment", "Submitted by", "Submitted at"]
SUMMARY_HEADER = ["Date", "Department", "Limit (USD)", "Requested (USD)", "Remaining (USD)"]
RAW = "RAW"  # RAW keeps text as text, so a supplier named "=1+1" can never run as a formula


def contiguous_groups(rows: list[int]) -> list[tuple[int, int]]:
    """[3,4,5,9] -> [(3,5),(9,9)]"""
    groups: list[tuple[int, int]] = []
    for r in sorted(rows):
        if groups and r == groups[-1][1] + 1:
            groups[-1] = (groups[-1][0], r)
        else:
            groups.append((r, r))
    return groups


class PaymentSheet:
    def __init__(self, credentials_file, spreadsheet_id: str):
        creds = Credentials.from_service_account_file(str(credentials_file), scopes=SCOPES)
        self._client = gspread.authorize(creds)
        self._spreadsheet_id = spreadsheet_id
        self._lock = threading.Lock()

    def _tab(self, spreadsheet, title: str, header: list[str]):
        try:
            return spreadsheet.worksheet(title)
        except gspread.WorksheetNotFound:
            ws = spreadsheet.add_worksheet(title=title, rows=200, cols=len(header))
            ws.update(range_name="A1", values=[header], value_input_option=RAW)
            ws.freeze(rows=1)
            ws.format("A1:Z1", {"textFormat": {"bold": True}})
            return ws

    def _delete_day(self, ws, day: str) -> None:
        col = ws.col_values(1)
        todo = [i + 1 for i, v in enumerate(col) if i > 0 and v == day]
        for start, end in reversed(contiguous_groups(todo)):
            ws.delete_rows(start, end)

    def publish(self, day: str, department: str, rows: list[Row], who: str, now: datetime) -> None:
        """Replace the department's rows for `day` with `rows`."""
        stamp = f"{now:%Y-%m-%d %H:%M}"
        values = [[day, r.supplier, r.amount, r.comment, who, stamp] for r in rows]
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            ws = self._tab(sp, dept_title(department), DEPT_HEADER)
            self._delete_day(ws, day)
            ws.append_rows(values, value_input_option=RAW, table_range="A1")

    def update_summary(self, day: str, department: str, limit: float, requested: float) -> None:
        row = [day, dept_title(department), limit, requested, round(limit - requested, 2)]
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            ws = self._tab(sp, SUMMARY, SUMMARY_HEADER)
            existing = ws.get_all_values()
            for i, r in enumerate(existing, start=1):
                if i > 1 and r[:2] == [day, dept_title(department)]:
                    ws.update(range_name=f"A{i}:E{i}", values=[row], value_input_option=RAW)
                    return
            ws.append_rows([row], value_input_option=RAW, table_range="A1")

    def ensure_tabs(self) -> None:
        """Create every department tab and Summary up front so finance sees them from day one."""
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            for d in DEPARTMENTS:
                self._tab(sp, dept_title(d), DEPT_HEADER)
            self._tab(sp, SUMMARY, SUMMARY_HEADER)
