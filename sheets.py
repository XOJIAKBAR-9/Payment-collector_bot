"""Publish payment requests to Google Sheets.

Each department tab has the same columns as the finance team's old "Uzb" tab:
row 1 = totals, row 2 = headers, data from row 3. Two extra columns (M, N) are hidden;
the bot uses them to find and replace a department's rows when a day's file is sent again.

Chinese suppliers from every department go to one "China" tab laid out like the old "Xitoy" tab;
its Zakupshik column holds the department, and hidden columns L:M play the same role.
"""
from __future__ import annotations

import threading
from datetime import datetime

import gspread
from google.oauth2.service_account import Credentials

from config import DEPARTMENTS, dept_title
from excel_io import TRANSFER_KEYS, ChinaRow, Row, is_transfer, parse_amount

SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]
SUMMARY = "Summary"
RAW = "RAW"  # RAW keeps text as text, so a supplier named "=1+1" can never run as a formula
USER = "USER_ENTERED"

# Same as the old sheet (blank headers stay blank), plus the two hidden bot columns.
HEADER = ["", "Day", "Код контрагента", "Supplier Uz", "Sum", "for What", "", "KM",
          "Berilishi kerak bo'lgan sana", "", "Priority", "", "Bot: date", "Bot: submitted by"]
SUMMARY_HEADER = ["Date", "Department", "Total (sum)", "Suppliers", "Submitted at"]
DATE_KEY_COL = 13  # M

CHINA = "China"
# Same as the old "Xitoy" tab. USD, Status, the payment days, Sezon and Prioritet are for finance.
CHINA_HEADER = ["Day", "Supplier Uz", "Invoice", "Yuan", "USD", "Status", "Payment Day", "Payment day",
                "Sezon", "Zakupshik", "Prioritet", "Bot: date", "Bot: submitted by"]
CHINA_DEPT_COL = 10  # J, Zakupshik
CHINA_DATE_KEY_COL = 12  # L
# Exchange rate (yuan per 1 USD) kept in the China tab so finance can change it. The bot reads it
# at each upload and writes USD as a fixed number, so changing the rate never alters earlier rows.
RATE_LABEL_CELL, RATE_CELL = "G1", "H1"
RATE_LABEL = "Kurs: 1$ = ¥"
DEFAULT_RATE = 6.615  # the rate behind the old Xitoy tab (¥5,880 -> $889)

# Cell colors copied from the finance sheet: (column index, condition, text, background, text color).
# They are conditional formatting rules, so a cell the payment manager edits later recolors too.
COLOR_RULES = [
    (5, "TEXT_EQ", "Zakup", "0000FF", "FFFFFF"),     # for What = Zakup: blue, white text
    (5, "TEXT_EQ", "Оплачено", "8ED873", None),      # for What = Оплачено (paid): green
] + [
    (6, "TEXT_CONTAINS", key, "FFFF00", None)        # comment about a transfer (Perechesleniya): yellow
    for key in TRANSFER_KEYS
]


CHINA_COLOR_RULES = [
    (2, "NOT_BLANK", None, "B7E1CD", None),              # Invoice: green, as in the old sheet
    (5, "TEXT_EQ", "Не оплачено", "FF0000", "FFFFFF"),   # Status unpaid: red, white text
    (5, "TEXT_EQ", "Оплачено", "8ED873", None),          # Status paid: green
]


def _rgb(hex_color: str) -> dict:
    return {"red": int(hex_color[0:2], 16) / 255, "green": int(hex_color[2:4], 16) / 255,
            "blue": int(hex_color[4:6], 16) / 255}


def color_rule_requests(sheet_id: int, rules: list[tuple] = COLOR_RULES) -> list[dict]:
    requests = []
    for i, (col, cond, text, bg, fg) in enumerate(rules):
        fmt = {"backgroundColor": _rgb(bg)}
        if fg:
            fmt["textFormat"] = {"foregroundColor": _rgb(fg)}
        requests.append({"addConditionalFormatRule": {"index": i, "rule": {
            "ranges": [{"sheetId": sheet_id, "startRowIndex": 2, "startColumnIndex": col,
                        "endColumnIndex": col + 1}],
            "booleanRule": {"condition": {"type": cond, **({"values": [{"userEnteredValue": text}]}
                                                           if text is not None else {})},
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


def to_usd(yuan: float, rate: float | None) -> float | str:
    """Yuan -> USD at `rate` yuan per dollar; blank when there is no usable rate."""
    return round(yuan / rate, 2) if rate else ""


def parse_rate(value) -> float | None:
    rate = parse_amount(value)
    return rate if rate and rate > 0 else None


def make_china_rows(dept: str, rows: list[ChinaRow], now: datetime, who: str,
                    rate: float | None = None) -> list[list]:
    iso, label = now.date().isoformat(), day_label(now)
    stamp = f"{who}, {now:%Y-%m-%d %H:%M}"
    return [[label, r.supplier, r.invoice, r.yuan, to_usd(r.yuan, rate), "", "", "", "", dept_title(dept), "",
             iso, stamp] for r in rows]


def old_rows(keys: list[str], iso: str) -> list[int]:
    """Sheet row numbers (1-based, data from row 3) whose date key is a day other than `iso`."""
    return [i + 1 for i, k in enumerate(keys) if i >= 2 and k.strip() and k.strip() != iso]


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
        self._cleared_day: str | None = None  # the day earlier rows were last cleared for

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

    def _ensure_colors(self, sp, ws, rules: list[tuple] = COLOR_RULES) -> None:
        if ws.id in self._colored:
            return
        meta = sp.fetch_sheet_metadata(
            params={"fields": "sheets(properties.sheetId,conditionalFormats)"})
        tab = next(s for s in meta["sheets"] if s["properties"]["sheetId"] == ws.id)
        have = [(cf["ranges"][0].get("startColumnIndex"), cf["booleanRule"]["condition"]["type"],
                 (cf["booleanRule"]["condition"].get("values") or [{}])[0].get("userEnteredValue"))
                for cf in tab.get("conditionalFormats", []) if "booleanRule" in cf]
        want = [(col, cond, text) for col, cond, text, _, _ in rules]
        if have != want:  # missing, or left by an older version of the bot: replace them all
            drop = [{"deleteConditionalFormatRule": {"sheetId": ws.id, "index": i}}
                    for i in reversed(range(len(tab.get("conditionalFormats", []))))]
            sp.batch_update({"requests": drop + color_rule_requests(ws.id, rules)})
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

    def _init_china_layout(self, ws) -> None:
        ws.update(range_name="D1", values=[["=SUBTOTAL(109,D3:D)", "=SUBTOTAL(109,E3:E)"]],
                  value_input_option=USER)
        ws.update(range_name="A2", values=[CHINA_HEADER], value_input_option=RAW)
        ws.freeze(rows=2)
        ws.format("A1:M2", {"textFormat": {"bold": True}})
        ws.format("A3:A", {"textFormat": {"bold": True}})
        ws.format("E2", {"backgroundColor": _rgb("FFFF00")})
        ws.format("C3:C", {"numberFormat": {"type": "TEXT"}})
        ws.format("D1:D", {"numberFormat": {"type": "CURRENCY", "pattern": "[$¥]#,##0"}})
        ws.format("E1:E", {"numberFormat": {"type": "CURRENCY", "pattern": "[$$]#,##0"}})
        ws.hide_columns(CHINA_DATE_KEY_COL - 1, CHINA_DATE_KEY_COL + 1)  # L:M

    def _china_tab(self, sp):
        ws = self._find(sp, CHINA)
        if ws is None:
            ws = sp.add_worksheet(title=CHINA, rows=1000, cols=len(CHINA_HEADER))
            self._init_china_layout(ws)
        elif _trim(ws.row_values(2)) != _trim(CHINA_HEADER):
            if sum(1 for r in ws.get_all_values() if any(r)) > 1:
                raise RuntimeError(f"'{ws.title}' tab has data in another layout; rename it so the bot can make its own")
            ws.clear()
            if ws.col_count < len(CHINA_HEADER):
                ws.add_cols(len(CHINA_HEADER) - ws.col_count)
            self._init_china_layout(ws)
        self._ensure_colors(sp, ws, CHINA_COLOR_RULES)
        return ws

    @staticmethod
    def _china_rate(ws) -> float | None:
        """The rate in H1; set up with the default the first time."""
        got = ws.get(f"{RATE_LABEL_CELL}:{RATE_CELL}", value_render_option="UNFORMATTED_VALUE")
        cells = (list(got[0]) if got else []) + [None, None]
        label, value = cells[0], cells[1]
        if label != RATE_LABEL:
            ws.update(range_name=RATE_LABEL_CELL, values=[[RATE_LABEL, DEFAULT_RATE]], value_input_option=RAW)
            ws.format(f"{RATE_LABEL_CELL}:{RATE_CELL}", {"textFormat": {"bold": True},
                                                       "backgroundColor": _rgb("FFFF00")})
            return DEFAULT_RATE
        return parse_rate(value)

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
    @staticmethod
    def _delete_day(ws, iso: str, key_col: int = DATE_KEY_COL, dept_col: int | None = None,
                    dept: str | None = None) -> None:
        keys = ws.col_values(key_col)
        depts = ws.col_values(dept_col) if dept_col else []
        todo = [i + 1 for i, v in enumerate(keys) if i >= 2 and v == iso
                and (dept_col is None or (depts[i] if i < len(depts) else "") == dept)]
        for start, end in reversed(contiguous_groups(todo)):
            ws.delete_rows(start, end)

    def _clear_old_days(self, sp, iso: str) -> None:
        """Delete every row from an earlier day in the department tabs and the China tab.

        Runs on the first upload of each day (from any department), so the sheet only ever shows
        today's requests. Rows without the bot's date key (typed in by hand) are kept.
        """
        if self._cleared_day == iso:
            return
        tabs = {w.title.casefold(): w for w in sp.worksheets()}
        targets = [(tabs.get(dept_title(d).casefold()), DATE_KEY_COL, HEADER) for d in DEPARTMENTS]
        targets.append((tabs.get(CHINA.casefold()), CHINA_DATE_KEY_COL, CHINA_HEADER))
        for ws, key_col, header in targets:
            if ws is None:
                continue
            values = ws.get_all_values()
            if len(values) < 2 or _trim(values[1]) != _trim(header):
                continue  # not a tab in the bot's layout: never touch it
            keys = [r[key_col - 1] if len(r) >= key_col else "" for r in values]
            for start, end in reversed(contiguous_groups(old_rows(keys, iso))):
                ws.delete_rows(start, end)
        self._cleared_day = iso

    @staticmethod
    def _append(ws, values: list[list], name_col: int) -> tuple[int, int]:
        first = max(len(ws.col_values(name_col)) + 1, 3)  # next free row under the Supplier column
        last = first + len(values) - 1
        if last > ws.row_count:
            ws.add_rows(last - ws.row_count + 100)
        ws.update(range_name=f"A{first}", values=values, value_input_option=RAW)
        return first, last

    def publish(self, dept: str, rows: list[Row], who: str, now: datetime,
                china: list[ChinaRow] | None = None) -> float | None:
        """Replace the department's rows for today with this file's rows.

        Each part is replaced only when the file has rows for it, so a file with only Chinese
        suppliers leaves today's Uzbek rows alone, and the other way round.
        Returns the yuan-per-dollar rate used for the China rows (None: no usable rate, USD left blank).
        """
        iso = now.date().isoformat()
        rate = None
        with self._lock:
            sp = self._client.open_by_key(self._spreadsheet_id)
            self._clear_old_days(sp, iso)
            if rows:
                ws = self._dept_tab(sp, dept)
                self._delete_day(ws, iso)
                self._append(ws, make_rows(dept, rows, now, who), 4)
            if china:
                ws = self._china_tab(sp)
                rate = self._china_rate(ws)
                self._delete_day(ws, iso, CHINA_DATE_KEY_COL, CHINA_DEPT_COL, dept_title(dept))
                first, last = self._append(ws, make_china_rows(dept, china, now, who, rate), 2)
                ws.batch_format([  # keep ¥ and $ on the new rows even if someone reformatted the column
                    {"range": f"D{first}:D{last}",
                     "format": {"numberFormat": {"type": "CURRENCY", "pattern": "[$¥]#,##0"}}},
                    {"range": f"E{first}:E{last}",
                     "format": {"numberFormat": {"type": "CURRENCY", "pattern": "[$$]#,##0"}}}])
        return rate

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
            self._china_rate(self._china_tab(sp))
            self._summary_tab(sp)
