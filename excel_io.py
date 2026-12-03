"""Payment-request Excel form: build it for category managers, parse what they send back."""
from __future__ import annotations

import datetime as dt
import io
import re
from dataclasses import dataclass, field
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

from suppliers import SupplierBook

# Headers use the same words as the finance sheet.
FORM_HEADERS = ["Supplier Uz", "Sum", "for What", "Commentariya", "Berilishi kerak bo'lgan sana"]
PURPOSES = ["Zakup", "Qarz", "Avans"]
PERECHESLENIYA = "Perechesleniya"  # in the comment: yellow cell, and the department gets "-Pr" in KM
FORM_ROWS = 200

SUPPLIER_KEYS = ("supplier", "поставщик", "postavshik", "ta'minotchi", "yetkazib beruvchi")
AMOUNT_KEYS = ("sum", "amount", "сумм", "summa", "miqdor")
PURPOSE_KEYS = ("for what", "назначение", "maqsad", "purpose")
TRANSFER_KEYS = ("perechesl", "перечисл")  # words that mark a bank transfer
COMMENT_KEYS = ("commentariya", "comment", "коммент", "izoh") + TRANSFER_KEYS
DATE_KEYS = ("berilishi", "sana", "due", "срок", "дата")
MAX_ERRORS = 10


@dataclass
class Row:
    supplier: str  # official name from the supplier list
    codes: list[str]  # one code normally; several when the list has the same name twice
    amount: float
    purpose: str  # for What: Zakup / Qarz / Avans
    comment: str  # column G, as typed; a comment about a transfer makes the KM "<Dept>-Pr"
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


# Dropdown source for "Supplier Uz" (row 2; Excel adjusts the row for the rows below). The cell's own
# text is the search: if it matches the start of any word of a supplier name, those suppliers are
# listed (first match at the top); otherwise the full A-Z list. Typing stays free (no strict check).
# Only old functions here: Excel does not recognise IFERROR inside a dropdown rule loaded from a
# file, and the arrow then does not open at all.
SUPPLIER_LIST_FORMULA = (
    '=IF($A2="",SUP_ALL,IF(COUNTIF(SUP_KEYS,$A2&"*")=0,SUP_ALL,'
    'OFFSET(SupSearch!$B$1,MATCH($A2&"*",SUP_KEYS,0)-1,0,COUNTIF(SUP_KEYS,$A2&"*"),1)))'
)


def build_template(book: SupplierBook) -> bytes:
    """The form. Supplier names (never codes) are offered as a dropdown from a hidden sheet."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Payment request"
    ws.append(FORM_HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for col, width in zip("ABCDE", (60, 18, 14, 28, 30)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"

    names = book.names()
    index = book.search_index()
    lst = wb.create_sheet("Suppliers")
    for n in names:
        lst.append([n])
    lst.sheet_state = "hidden"
    srch = wb.create_sheet("SupSearch")
    for key, name in index:
        srch.append([key, name])
    srch.sheet_state = "hidden"
    for dn, ref in (("SUP_ALL", f"Suppliers!$A$1:$A${max(len(names), 1)}"),
                    ("SUP_KEYS", f"SupSearch!$A$1:$A${max(len(index), 1)}")):
        wb.defined_names[dn] = DefinedName(dn, attr_text=ref)

    last = FORM_ROWS + 1
    dv_supplier = DataValidation(type="list", formula1=SUPPLIER_LIST_FORMULA,
                                 allow_blank=True, showErrorMessage=False)
    dv_supplier.promptTitle, dv_supplier.prompt = "Supplier", "1C DAGI BILAN BIR XIL NOM BO'LISHI SHART! Nomning boshini yozing, so'ng strelkani bosib ro'yxatdan tanlang"
    dv_supplier.showInputMessage = True
    dv_purpose = DataValidation(type="list", formula1='"' + ",".join(PURPOSES) + '"',
                                allow_blank=True, showErrorMessage=False)
    # Pick "Perechesleniya" from the list so it is never misspelled; other text is still allowed.
    dv_comment = DataValidation(type="list", formula1=f'"{PERECHESLENIYA}"',
                                allow_blank=True, showErrorMessage=False)
    for dv in (dv_supplier, dv_purpose, dv_comment):
        ws.add_data_validation(dv)
    dv_supplier.add(f"A2:A{last}")
    dv_purpose.add(f"C2:C{last}")
    dv_comment.add(f"D2:D{last}")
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
                       "comment": find(COMMENT_KEYS), "due": find(DATE_KEYS)}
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
        out.errors.append("Sarlavha qatori topilmadi. Bot yuborgan shakldan foydalaning "
                          "(ustunlar: Supplier Uz, Sum, for What, Commentariya, Berilishi kerak bo'lgan sana).")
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
            out.errors.append(f"{line}-qator: ta'minotchi bo'sh")
            continue
        if amount is None:
            out.errors.append(f"{line}-qator ({typed}): summa son emas")
            continue
        if amount <= 0:
            out.errors.append(f"{line}-qator ({typed}): summa 0 dan katta bo'lishi kerak")
            continue
        m = book.lookup(typed)
        if m.name is None:
            hint = f" Ehtimol, quyidagilardan biri: {'; '.join(m.suggestions)}?" if m.suggestions else ""
            out.errors.append(f"{line}-qator: '{typed}' ta'minotchilar ro'yxatida yo'q.{hint}")
            continue
        if len(m.codes) > 1:
            out.warnings.append(f"{m.name} ro'yxatda {len(m.codes)} ta kod bilan uchraydi "
                                f"({', '.join(m.codes)}); barchasi yozildi, to'lov menejeri bittasini tanlaydi.")
        purpose = str(cell(r, "purpose")).strip() if cell(r, "purpose") is not None else ""
        comment = str(cell(r, "comment")).strip() if cell(r, "comment") is not None else ""
        if is_transfer(purpose):  # "Perechesleniya" typed under "for What" is moved to the comment
            comment = f"{PERECHESLENIYA}, {comment}" if comment else PERECHESLENIYA
            purpose = ""
        out.rows.append(Row(m.name, m.codes, round(amount, 2), purpose, comment,
                            format_due(cell(r, "due"))))
    if len(out.errors) > MAX_ERRORS:
        more = len(out.errors) - MAX_ERRORS
        out.errors = out.errors[:MAX_ERRORS] + [f"... va yana {more} ta"]
    return out
