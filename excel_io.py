"""Payment-request Excel template: build it for managers, parse what they send back."""
from __future__ import annotations

import io
import re
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

SUPPLIER_KEYS = ("supplier", "поставщик", "postavshik", "ta'minotchi", "yetkazib beruvchi")
AMOUNT_KEYS = ("amount", "сумм", "summa", "miqdor")
COMMENT_KEYS = ("comment", "коммент", "примеч", "izoh")
MAX_ERRORS = 10


@dataclass
class Row:
    supplier: str
    amount: float
    comment: str


def parse_amount(value) -> float | None:
    """Number or text like '1 200,50' -> 1200.5. None when it is not a number."""
    if isinstance(value, bool) or value is None:
        return None
    if isinstance(value, (int, float)):
        return float(value)
    text = re.sub(r"[\s $]", "", str(value))
    if not text:
        return None
    if "," in text and "." in text:
        text = text.replace(",", "")
    else:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def build_template() -> bytes:
    wb = Workbook()
    ws = wb.active
    ws.title = "Payment request"
    ws.append(["Supplier", "Amount (USD)", "Comment"])
    for cell in ws[1]:
        cell.font = Font(bold=True)
    ws.column_dimensions["A"].width = 38
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 40
    ws.freeze_panes = "A2"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _find_columns(rows: list[tuple]) -> tuple[int, int, int, int | None] | None:
    """(header_row_index, supplier_col, amount_col, comment_col) from the first rows."""
    for i, row in enumerate(rows[:15]):
        cells = [str(c).strip().lower() if c is not None else "" for c in row]

        def find(keys):
            for j, c in enumerate(cells):
                if c and any(k in c for k in keys):
                    return j
            return None

        s, a = find(SUPPLIER_KEYS), find(AMOUNT_KEYS)
        if s is not None and a is not None and s != a:
            return i, s, a, find(COMMENT_KEYS)
    return None


def parse_submission(path: Path) -> tuple[list[Row], list[str]]:
    """Return (rows, errors). Errors mean the file must not be accepted."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb.worksheets[0]
        all_rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    cols = _find_columns(all_rows)
    if not cols:
        return [], ["Header row not found. Use the template from /template "
                    "(columns: Supplier, Amount (USD), Comment)."]
    header, s_col, a_col, c_col = cols
    rows: list[Row] = []
    errors: list[str] = []
    for idx in range(header + 1, len(all_rows)):
        r = all_rows[idx]

        def cell(j):
            return r[j] if j is not None and j < len(r) else None

        supplier = str(cell(s_col)).strip() if cell(s_col) is not None else ""
        raw_amount = cell(a_col)
        if not supplier and (raw_amount is None or str(raw_amount).strip() == ""):
            continue
        line = idx + 1
        amount = parse_amount(raw_amount)
        if not supplier:
            errors.append(f"Row {line}: supplier is empty")
        elif amount is None:
            errors.append(f"Row {line} ({supplier}): amount is not a number")
        elif amount <= 0:
            errors.append(f"Row {line} ({supplier}): amount must be greater than 0")
        else:
            comment = cell(c_col)
            rows.append(Row(supplier, round(amount, 2), str(comment).strip() if comment is not None else ""))
    if len(errors) > MAX_ERRORS:
        errors = errors[:MAX_ERRORS] + [f"... and {len(errors) - MAX_ERRORS} more"]
    return rows, errors
