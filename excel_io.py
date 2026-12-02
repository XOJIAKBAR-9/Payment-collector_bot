"""Payment-request Excel form: build it for category managers, parse what they send back."""
from __future__ import annotations

import datetime as dt
import io
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font
from openpyxl.worksheet.datavalidation import DataValidation

from suppliers import SupplierBook

# Headers use the same words as the finance sheet.
FORM_HEADERS = ["Supplier Uz", "Sum", "for What", "Perechesleniya", "Berilishi kerak bo'lgan sana"]
PURPOSES = ["Zakup", "Qarz", "Avans"]
PERECHESLENIYA = "Perechesleniya"  # bank transfer: yellow cell, and the department gets "-Pr" in KM
FORM_ROWS = 200

SUPPLIER_KEYS = ("supplier", "поставщик", "postavshik", "ta'minotchi", "yetkazib beruvchi")
AMOUNT_KEYS = ("sum", "amount", "сумм", "summa", "miqdor")
PURPOSE_KEYS = ("for what", "назначение", "maqsad", "purpose")
TRANSFER_KEYS = ("perechesl", "перечисл", "o'tkazma")
DATE_KEYS = ("berilishi", "sana", "due", "срок", "дата")
MAX_ERRORS = 10


@dataclass
class Row:
    supplier: str  # official name from the supplier list
    codes: list[str]  # one code normally; several when the list has the same name twice
    amount: float
    purpose: str  # for What: Zakup / Qarz / Avans
    transfer: str  # column G: PERECHESLENIYA, or whatever else was typed
    due: str


@dataclass
class Result:
    rows: list[Row] = field(default_factory=list)
    errors: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def parse_amount(value) -> float | None:
    """Number or text like '1 200 000,50' -> 1200000.5. None when it is not a number."""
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


def is_transfer(text: str) -> bool:
    t = text.strip().lower()
    return bool(t) and any(k in t for k in TRANSFER_KEYS)


def format_due(value) -> str:
    """Dates are written like the finance sheet writes them: '21-June'."""
    if isinstance(value, (dt.datetime, dt.date)):
        return f"{value.day}-{value:%B}"
    return str(value).strip() if value is not None else ""


def build_template(names: list[str]) -> bytes:
    """The form. Supplier names (never codes) are offered as a dropdown from a hidden sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Payment request"
    ws.append(FORM_HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col, width in zip("ABCDE", (60, 18, 14, 18, 30)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"

    lst = wb.create_sheet("Suppliers")
    for n in names:
        lst.append([n])
    lst.sheet_state = "hidden"

    last = FORM_ROWS + 1
    dv_supplier = DataValidation(type="list", formula1=f"=Suppliers!$A$1:$A${max(len(names), 1)}",
                                 allow_blank=True, showErrorMessage=False)
    dv_supplier.promptTitle, dv_supplier.prompt = "Supplier", "Pick the supplier from the list"
    dv_supplier.showInputMessage = True
    dv_purpose = DataValidation(type="list", formula1='"' + ",".join(PURPOSES) + '"',
                                allow_blank=True, showErrorMessage=False)
    dv_transfer = DataValidation(type="list", formula1=f'"{PERECHESLENIYA}"',
                                 allow_blank=True, showErrorMessage=False)
    for dv in (dv_supplier, dv_purpose, dv_transfer):
        ws.add_data_validation(dv)
    dv_supplier.add(f"A2:A{last}")
    dv_purpose.add(f"C2:C{last}")
    dv_transfer.add(f"D2:D{last}")
    for r in range(2, last + 1):
        ws[f"B{r}"].number_format = "#,##0"
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _find_columns(rows: list[tuple]) -> tuple[int, dict[str, int | None]] | None:
    for i, row in enumerate(rows[:15]):
        cells = [str(c).strip().lower() if c is not None else "" for c in row]

        def find(keys):
            for j, c in enumerate(cells):
                if c and any(k in c for k in keys):
                    return j
            return None

        s, a = find(SUPPLIER_KEYS), find(AMOUNT_KEYS)
        if s is not None and a is not None and s != a:
            return i, {"supplier": s, "amount": a, "purpose": find(PURPOSE_KEYS),
                       "transfer": find(TRANSFER_KEYS), "due": find(DATE_KEYS)}
    return None


def parse_submission(path: Path, book: SupplierBook) -> Result:
    """Check the form and look every supplier up. Any error means nothing may be uploaded."""
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = next((w for w in wb.worksheets if w.sheet_state == "visible"), wb.worksheets[0])
        all_rows = [tuple(r) for r in ws.iter_rows(values_only=True)]
    finally:
        wb.close()
    out = Result()
    found = _find_columns(all_rows)
    if not found:
        out.errors.append("Header row not found. Use the form the bot sent you "
                          "(columns: Supplier Uz, Sum, for What, Berilishi kerak bo'lgan sana).")
        return out
    header, cols = found

    def cell(r, key):
        j = cols[key]
        return r[j] if j is not None and j < len(r) else None

    for idx in range(header + 1, len(all_rows)):
        r = all_rows[idx]
        typed = str(cell(r, "supplier")).strip() if cell(r, "supplier") is not None else ""
        raw_amount = cell(r, "amount")
        if not typed and (raw_amount is None or str(raw_amount).strip() == ""):
            continue
        line = idx + 1
        amount = parse_amount(raw_amount)
        if not typed:
            out.errors.append(f"Row {line}: supplier is empty")
            continue
        if amount is None:
            out.errors.append(f"Row {line} ({typed}): sum is not a number")
            continue
        if amount <= 0:
            out.errors.append(f"Row {line} ({typed}): sum must be greater than 0")
            continue
        m = book.lookup(typed)
        if m.name is None:
            hint = f" Did you mean: {'; '.join(m.suggestions)}?" if m.suggestions else ""
            out.errors.append(f"Row {line}: supplier '{typed}' is not in the supplier list.{hint}")
            continue
        if len(m.codes) > 1:
            out.warnings.append(f"{m.name} has {len(m.codes)} codes in the supplier list "
                                f"({', '.join(m.codes)}); all were written, the payment manager will pick one.")
        purpose = str(cell(r, "purpose")).strip() if cell(r, "purpose") is not None else ""
        transfer = str(cell(r, "transfer")).strip() if cell(r, "transfer") is not None else ""
        if is_transfer(purpose):  # "Perechesleniya" typed under "for What" is still a transfer
            purpose, transfer = "", PERECHESLENIYA
        elif is_transfer(transfer):
            transfer = PERECHESLENIYA
        out.rows.append(Row(m.name, m.codes, round(amount, 2), purpose, transfer,
                            format_due(cell(r, "due"))))
    if len(out.errors) > MAX_ERRORS:
        more = len(out.errors) - MAX_ERRORS
        out.errors = out.errors[:MAX_ERRORS] + [f"... and {more} more"]
    return out
