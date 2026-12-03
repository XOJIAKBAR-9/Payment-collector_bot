"""Publish payment requests to Google Sheets.

Each department tab has the same columns as the finance team's old "Uzb" tab:
row 1 = totals, row 2 = headers, data from row 3. Two extra columns (M, N) are hidden;
the bot uses them to find and replace a department's rows when a day's file is sent again.
"""
from __future__ import annotations

import threading
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

from config import DEPARTMENTS, dept_title
from excel_io import TRANSFER_KEYS, Row, is_transfer

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SUMMARY = "Summary"
RAW = "RAW"  # RAW keeps text as text, so a supplier named "=1+1" can never run as a formula
USER = "USER_ENTERED"

# Same as the old sheet (blank headers stay blank), plus the two hidden bot columns.
HEADER = ["", "Day", "Код контрагента", "Supplier Uz", "Sum", "for What", "", "KM",
          "Berilishi kerak bo'lgan sana", "", "Priority", "", "Bot: date", "Bot: submitted by"]
SUMMARY_HEADER = ["Date", "Department", "Total (sum)", "Suppliers", "Submitted at"]
DATE_KEY_COL = 13  # M

# Cell colors copied from the finance sheet: (column index, condition, text, background, text color).
# They are conditional formatting rules, so a cell the payment manager edits later recolors too.
COLOR_RULES = [
    (5, "TEXT_EQ", "Zakup", "0000FF", "FFFFFF"),     # for What = Zakup: blue, white text
    (5, "TEXT_EQ", "Оплачено", "8ED873", None),      # for What = Оплачено (paid): green
] + [
    (6, "TEXT_CONTAINS", key, "FFFF00", None)        # comment about a transfer (Perechesleniya): yellow
    for key in TRANSFER_KEYS
]


def _rgb(hex_color: str) -> dict:
    return {"red": int(hex_color[0:2], 16) / 255, "green": int(hex_color[2:4], 16) / 255,
            "blue": int(hex_color[4:6], 16) / 255}


def color_rule_requests(sheet_id: int) -> list[dict]:
    requests = []
    for i, (col, cond, text, bg, fg) in enumerate(COLOR_RULES):
        fmt = {"backgroundColor": _rgb(bg)}
        if fg:
            fmt["textFormat"] = {"foregroundColor": _rgb(fg)}
        requests.append({"addConditionalFormatRule": {"index": i, "rule": {
            "ranges": [{"sheetId": sheet_id, "startRowIndex": 2, "startColumnIndex": col,
                        "endColumnIndex": col + 1}],
            "booleanRule": {"condition": {"type": cond, "values": [{"userEnteredValue": text}]},
                            "format": fmt}}}})
    return requests


def contiguous_groups(rows: list[int]) -> list[tuple[int, int]]:
    """[3,4,5,9] -> [(3,5),(9,9)]"""
    groups: list[tuple[int, int]] = []
    for r in sorted(rows):
        if groups and r == groups[-1][1] + 1:
            groups[-1] = (groups[-1][0], r)
        else:
            groups.append((r, r))
    return groups


def day_label(now: datetime) -> str:
    """'2-December', the way the Day column is written in the finance sheet."""
    return f"{now.day}-{now:%B}"


def make_rows(dept: str, rows: list[Row], now: datetime, who: str) -> list[list]:
    iso, label = now.date().isoformat(), day_label(now)
    stamp = f"{who}, {now:%Y-%m-%d %H:%M}"
    return [["", label, " / ".join(r.codes), r.supplier, r.amount, r.purpose, r.comment,
             dept_title(dept) + ("-Pr" if is_transfer(r.comment) else ""),
             r.due, "", "", "", iso, stamp] for r in rows]


def _trim(values: list[str]) -> list[str]:
    values = list(values)
    while values and values[-1] == "":
        values.pop()
    return values


class PaymentSheet:
    def __init__(self, credentials_file, spreadsheet_id: str):
        creds = Credentials.from_service_account_file(str(credentials_file), scopes=SCOPES)
        self._client = gspread.authorize(creds)
        self._spreadsheet_id = spreadsheet_id
        self._lock = threading.Lock()
        self._colored: set[int] = set()  # tabs already checked for color rules

    # ---- tabs ----
    def _init_dept_layout(self, ws) -> None:
        ws.update(range_name="E1", values=[["=SUBTOTAL(109,E3:E)"]], value_input_option=USER)
        ws.update(range_name="A2", values=[HEADER], value_input_option=RAW)
        ws.freeze(rows=2)
        ws.format("A2:N2", {"textFormat": {"bold": True}})
        ws.format("E1:E", {"numberFormat": {"type": "NUMBER", "pattern": "#,##0"}})
        ws.format("E3:E", {"numberFormat": {"type": "NUMBER", "pattern": "#,##0"}})
        ws.hide_columns(DATE_KEY_COL - 1, DATE_KEY_COL + 1)  # M:N

    @staticmethod
    def _find(sp, title: str):
        """Google tab names are case-insensitive, so 'Newborn' and 'NewBorn' are the same tab."""
        for w in sp.worksheets():
            if w.title.casefold() == title.casefold():
                return w
        return None

    def _ensure_colors(self, sp, ws) -> None:
        if ws.id in self._colored:
            return
        meta = sp.fetch_sheet_metadata(
            params={"fields": "sheets(properties.sheetId,conditionalFormats)"})
        tab = next(s for s in meta["sheets"] if s["properties"]["sheetId"] == ws.id)
        have = [(cf["ranges"][0].get("startColumnIndex"), cf["booleanRule"]["condition"]["type"],
                 cf["booleanRule"]["condition"]["values"][0]["userEnteredValue"])
                for cf in tab.get("conditionalFormats", []) if "booleanRule" in cf]
        want = [(col, cond, text) for col, cond, text, _, _ in COLOR_RULES]
        if have != want:  # missing, or left by an older version of the bot: replace them all
            drop = [{"deleteConditionalFormatRule": {"sheetId": ws.id, "index": i}}
                    for i in reversed(range(len(tab.get("conditionalFormats", []))))]
            sp.batch_update({"requests": drop + color_rule_requests(ws.id)})
        self._colored.add(ws.id)

    def _dept_tab(self, sp, dept: str):
        ws = self._dept_tab_layout(sp, dept)
        self._ensure_colors(sp, ws)
        return ws

    def _dept_tab_layout(self, sp, dept: str):
        title = dept_title(dept)
        ws = self._find(sp, title)
        if ws is None:
            ws = sp.add_worksheet(title=title, rows=1000, cols=len(HEADER))
            self._init_dept_layout(ws)
            return ws
        if _trim(ws.row_values(2)) == _trim(HEADER):
            if ws.title != title:
                ws.update_title(title)
            return ws
        # A tab from an older version of the bot has a different layout.
        if sum(1 for r in ws.get_all_values() if any(r)) <= 1:
            ws.clear()
            if ws.col_count < len(HEADER):
                ws.add_cols(len(HEADER) - ws.col_count)
            self._init_dept_layout(ws)
            return ws
        old = {w.title.casefold() for w in sp.worksheets()}
        n, new_title = 1, f"{title} (old)"
        while new_title.casefold() in old:
            n += 1
            new_title = f"{title} (old {n})"
        ws.update_title(new_title)
        return self._dept_tab_layout(sp, dept)

    def _summary_tab(self, sp):
        ws = self._find(sp, SUMMARY)
        if ws is not None:
            if _trim(ws.row_values(1)) != SUMMARY_HEADER:
                ws.update(range_name="A1", values=[SUMMARY_HEADER], value_input_option=RAW)
            return ws
        ws = sp.add_worksheet(title=SUMMARY, rows=200, cols=len(SUMMARY_HEADER))
        ws.update(range_name="A1", values=[SUMMARY_HEADER], value_input_option=RAW)
        ws.freeze(rows=1)
        ws.format("A1:Z1", {"textFormat": {"bold": True}})
        return ws

    # ---- writing ----
    def _delete_day(self, ws, iso: str) -> None:
        col = ws.col_values(DATE_KEY_COL)
        todo = [i + 1 for i, v in enumerate(col) if i >= 2 and v == iso]
        for start, end in reversed(contiguous_groups(todo)):
            ws.delete_rows(start, end)

    def publish(self, dept: str, rows: list[Row], who: str, now: datetime) -> None:
        """Replace the department's rows for today's date with `rows`."""
        values = make_rows(dept, rows, now, who)
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            ws = self._dept_tab(sp, dept)
            self._delete_day(ws, now.date().isoformat())
            first = len(ws.col_values(4)) + 1  # next free row under the Supplier column
            first = max(first, 3)
            last = first + len(values) - 1
            if last > ws.row_count:
                ws.add_rows(last - ws.row_count + 100)
            ws.update(range_name=f"A{first}", values=values, value_input_option=RAW)

    def update_summary(self, day: str, department: str, total: float, suppliers: int, now: datetime) -> None:
        row = [day, dept_title(department), total, suppliers, f"{now:%Y-%m-%d %H:%M}"]
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            ws = self._summary_tab(sp)
            for i, r in enumerate(ws.get_all_values(), start=1):
                if i > 1 and r[:2] == [day, dept_title(department)]:
                    ws.update(range_name=f"A{i}:E{i}", values=[row], value_input_option=RAW)
                    return
            ws.append_rows([row], value_input_option=RAW, table_range="A1")

    def ensure_tabs(self) -> None:
        """Create every department tab and Summary up front so finance sees them from day one."""
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            for d in DEPARTMENTS:
                self._dept_tab(sp, d)
            self._summary_tab(sp)
