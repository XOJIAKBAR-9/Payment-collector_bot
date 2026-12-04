import datetime as dt
import sys
from pathlib import Path

import pytest

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook

from db import Database
from excel_io import CHINA_HEADERS, ChinaRow, build_template, parse_amount, parse_submission, Row
from sheets import (DEFAULT_RATE, parse_rate, to_usd, CHINA_COLOR_RULES, CHINA_DATE_KEY_COL, CHINA_DEPT_COL, CHINA_HEADER, COLOR_RULES,
                    color_rule_requests, contiguous_groups, day_label, make_china_rows, make_rows, old_rows)
from suppliers import SupplierBook, normalize

SUPPLIERS = [
    ("A00-00001", "А.САХИЙ ЯНГИ G-83 ГУЛМУРОД ТАШКЕНТ"),
    ("A00-00002", "А.САХИЙ ЯНГИ G-38 ЖАВОХИР ТАШКЕНТ"),
    ("A00-00003", "Aqida kids P-11"),
    ("A00-00004", "Zukko Kitobxon"),
    ("C-0002766", "zukko kitobxon"),  # same name, second code
]


@pytest.fixture
def book(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.append(["Код контрагента", "Наименование контрагента"])
    for r in SUPPLIERS:
        ws.append(list(r))
    p = tmp_path / "suppliers.xlsx"
    wb.save(p)
    return SupplierBook(p)


def form(tmp_path, rows, header=("Supplier Uz", "Sum", "for What", "Commentariya", "Berilishi kerak bo'lgan sana")):
    wb = Workbook()
    ws = wb.active
    ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    p = tmp_path / "f.xlsx"
    wb.save(p)
    return p


def test_parse_amount():
    assert parse_amount(1200) == 1200.0
    assert parse_amount("1 200 000,50") == 1200000.5
    assert parse_amount("1,200,000.50") == 1200000.5
    assert parse_amount("abc") is None
    assert parse_amount(None) is None
    assert parse_amount(True) is None


def test_normalize_ignores_case_and_punctuation():
    assert normalize("A.SAXIY  G-83") == normalize("a saxiy g83")


def test_lookup_exact_ignoring_case_and_punctuation(book):
    m = book.lookup("aqida KIDS p-11")
    assert m.name == "Aqida kids P-11" and m.codes == ["A00-00003"]


def test_lookup_never_guesses_a_similar_name(book):
    # G-38 and G-83 differ by two digits: they must not be confused, only suggested.
    m = book.lookup("А.САХИЙ ЯНГИ G-48 ГУЛМУРОД ТАШКЕНТ")
    assert m.name is None and m.codes == []
    assert "А.САХИЙ ЯНГИ G-83 ГУЛМУРОД ТАШКЕНТ" in m.suggestions


def test_lookup_same_name_two_codes(book):
    m = book.lookup("ZUKKO KITOBXON")
    assert sorted(m.codes) == ["A00-00004", "C-0002766"]


def test_book_reloads_when_file_changes(book, tmp_path):
    assert book.lookup("New Supplier").name is None
    wb = Workbook()
    ws = wb.active
    ws.append(["Код контрагента", "Наименование контрагента"])
    ws.append(["A00-09999", "New Supplier"])
    wb.save(book._path)
    import os
    os.utime(book._path, (book._mtime + 10, book._mtime + 10))
    assert book.lookup("new supplier").codes == ["A00-09999"]


def test_parse_submission_ok(tmp_path, book):
    p = form(tmp_path, [
        ("aqida kids p-11", 30000000, "Zakup", "Perechesleniya orqali, juma kuni", dt.datetime(2026, 12, 21)),
        (None, None, None, None, None),
        ("А.САХИЙ ЯНГИ G-83 ГУЛМУРОД ТАШКЕНТ", "25 000 000,5", None, None, "5-December"),
        ("Aqida kids P-11", 10, "Perechesleniya", None, None),
    ])
    res = parse_submission(p, book)
    assert res.errors == [] and res.warnings == []
    assert [(r.supplier, r.codes, r.amount, r.purpose, r.comment, r.due) for r in res.rows] == [
        ("Aqida kids P-11", ["A00-00003"], 30000000.0, "Zakup", "Perechesleniya orqali, juma kuni", "21-December"),
        ("А.САХИЙ ЯНГИ G-83 ГУЛМУРОД ТАШКЕНТ", ["A00-00001"], 25000000.5, "", "", "5-December"),
        # "Perechesleniya" typed under "for What" is moved to the comment
        ("Aqida kids P-11", ["A00-00003"], 10.0, "", "Perechesleniya", ""),
    ]


def test_parse_submission_errors(tmp_path, book):
    p = form(tmp_path, [("Aqida kids P-11", "lots"), ("", 50), ("Aqida kids P-11", -5),
                        ("Aqida kidz P-11", 100)])
    res = parse_submission(p, book)
    assert res.rows == []
    assert len(res.errors) == 4
    assert res.errors[0].startswith("2-qator")
    assert "ro'yxatida yo'q" in res.errors[3] and "Aqida kids P-11" in res.errors[3]


def test_parse_submission_warns_about_two_codes(tmp_path, book):
    res = parse_submission(form(tmp_path, [("Zukko Kitobxon", 10, "Qarz")]), book)
    assert res.errors == []
    assert len(res.rows[0].codes) == 2 and "2 ta kod" in res.warnings[0]


def test_missing_header(tmp_path, book):
    res = parse_submission(form(tmp_path, [("x", 1)], header=("foo", "bar")), book)
    assert res.errors and "Sarlavha" in res.errors[0]


def excel_block(index, query):
    q = query.lower()
    hits = [i for i, (k, _) in enumerate(index) if k.lower().startswith(q)]
    if not hits:
        return None
    assert hits == list(range(hits[0], hits[-1] + 1)), "matches must be one contiguous block"
    return [n for _, n in index[hits[0]:hits[-1] + 1]]


def test_supplier_cell_text_gives_suggestions(tmp_path):
    p = tmp_path / "s.xlsx"
    wb = Workbook(); ws = wb.active
    ws.append(["Код контрагента", "Наименование контрагента"])
    for i, n in enumerate(["AVA KIDS", "Kids Ava Group", "Aprotex", "Sunbaby", "Prom Textile"]):
        ws.append([f"A-{i}", n])
    wb.save(p)
    idx = SupplierBook(p).search_index()
    assert excel_block(idx, "ava kids") == ["AVA KIDS"]
    assert set(excel_block(idx, "ava")) == {"AVA KIDS", "Kids Ava Group"} or excel_block(idx, "ava") == ["AVA KIDS"]
    assert excel_block(idx, "zzz") is None
    from excel_io import SUPPLIER_LIST_FORMULA
    assert len(SUPPLIER_LIST_FORMULA) < 255
    assert "IFERROR" not in SUPPLIER_LIST_FORMULA  # breaks the dropdown in Excel (arrow does not open)


def test_template_has_dropdown_without_codes(tmp_path, book):
    p = tmp_path / "t.xlsx"
    p.write_bytes(build_template(book))
    wb = load_workbook(p)
    form_ws, list_ws, china_ws = wb["Uzb"], wb["Suppliers"], wb["China"]
    assert list_ws.sheet_state == "hidden"
    assert [ws.title for ws in wb if ws.sheet_state == "visible"] == ["Uzb", "China"]
    assert [c.value for c in china_ws[1]] == CHINA_HEADERS == ["Supplier Uz", "Invoice", "Yuan"]
    assert [c.value for c in form_ws[1]] == ["Supplier Uz", "Sum", "for What", "Commentariya",
                                             "Berilishi kerak bo'lgan sana"]
    assert len(form_ws.data_validations.dataValidation) == 3  # supplier, for What and Commentariya (Perechesleniya choice)
    everything = [c.value for ws in wb for row in ws.iter_rows() for c in row if c.value]
    assert not any("A00-" in str(v) or "C-000" in str(v) for v in everything)  # managers never see codes
    res = parse_submission(p, book)  # an empty form parses to nothing, without errors
    assert res.rows == [] and res.errors == []


def test_make_rows_matches_old_sheet_columns():
    now = dt.datetime(2026, 12, 2, 14, 5)
    rows = make_rows("newborn", [Row("Aqida kids P-11", ["A00-00003"], 5000000.0, "Zakup", "", "5-December"),
                                 Row("Aqida kids P-11", ["A00-00003"], 7.0, "Zakup", "Perechesleniya", ""),
                                 Row("Aqida kids P-11", ["A00-00003"], 8.0, "Zakup", "Toshkentdan oladi", "")],
                     now, "Ann")
    r = rows[0]
    assert day_label(now) == "2-December"
    # A..L as in the old sheet, then the hidden bot columns M, N
    assert r[:12] == ["", "2-December", "A00-00003", "Aqida kids P-11", 5000000.0, "Zakup", "",
                      "NewBorn", "5-December", "", "", ""]
    assert r[12] == "2026-12-02" and "Ann" in r[13] and len(r) == 14
    # Perechesleniya: yellow G cell and "-Pr" after the department name, as in the finance sheet
    assert rows[1][6] == "Perechesleniya" and rows[1][7] == "NewBorn-Pr"
    # any other comment is written to column G as typed, with no suffix
    assert rows[2][6] == "Toshkentdan oladi" and rows[2][7] == "NewBorn"


def test_color_rules_match_old_sheet():
    reqs = color_rule_requests(42)
    assert len(reqs) == len(COLOR_RULES) == 4  # Zakup, Оплачено, and two spellings of Perechesleniya
    rules = {r["addConditionalFormatRule"]["rule"]["booleanRule"]["condition"]["values"][0]["userEnteredValue"]:
             r["addConditionalFormatRule"]["rule"] for r in reqs}
    zakup = rules["Zakup"]["booleanRule"]["format"]
    assert zakup["backgroundColor"] == {"red": 0.0, "green": 0.0, "blue": 1.0}  # #0000FF
    assert zakup["textFormat"]["foregroundColor"] == {"red": 1.0, "green": 1.0, "blue": 1.0}
    yellow = rules["perechesl"]  # "contains", so a longer comment about a transfer stays yellow
    assert yellow["booleanRule"]["condition"]["type"] == "TEXT_CONTAINS"
    assert yellow["booleanRule"]["format"]["backgroundColor"] == {"red": 1.0, "green": 1.0, "blue": 0.0}
    assert yellow["ranges"][0]["startColumnIndex"] == 6  # column G
    assert rules["Zakup"]["ranges"][0]["startColumnIndex"] == 5  # column F


def test_db_submissions(tmp_path):
    db = Database(tmp_path / "x.db")
    assert db.get_submission("2026-12-02", "boys") is None
    db.save_submission("2026-12-02", "boys", 500, 1, "t", 2)
    db.save_submission("2026-12-02", "boys", 700, 1, "t2", 3)
    assert db.get_submission("2026-12-02", "boys") == (700, 3, "t2")
    assert db.get_submission("2026-12-03", "boys") is None


def test_contiguous_groups():
    assert contiguous_groups([9, 3, 4, 5]) == [(3, 5), (9, 9)]
    assert contiguous_groups([]) == []


@pytest.mark.skipif(not (ROOT / "suppliers.xlsx").exists(), reason="real supplier list not present")
def test_every_real_supplier_name_finds_its_own_code():
    real = SupplierBook(ROOT / "suppliers.xlsx")
    names = real.names()
    assert len(names) > 500
    for n in names:
        m = real.lookup(n)
        assert m.name == n and m.codes


def two_sheet_form(tmp_path, uzb_rows, china_rows, china_title="China"):
    wb = Workbook()
    ws = wb.active
    ws.title = "Uzb"
    ws.append(["Supplier Uz", "Sum", "for What", "Commentariya", "Berilishi kerak bo'lgan sana"])
    for r in uzb_rows:
        ws.append(list(r))
    ch = wb.create_sheet(china_title)
    ch.append(["Supplier Uz", "Invoice", "Yuan"])
    for r in china_rows:
        ch.append(list(r))
    p = tmp_path / "two.xlsx"
    wb.save(p)
    return p


def test_china_sheet_is_read_as_typed(tmp_path, book):
    p = two_sheet_form(tmp_path, [("Aqida kids P-11", 1000, "Zakup", "", "")],
                       [("АНЯНГ ТОРГОВЫЙ ЦЕНТР PPH BABY B305 CUI BING", "2606-M1001-052", 5880),
                        ("ANYANG MERSEVSI PIJAMA", "2606-M0902-015", "48 972"),
                        (None, None, None)])
    res = parse_submission(p, book)
    assert res.errors == []
    assert [r.supplier for r in res.rows] == ["Aqida kids P-11"]
    assert res.china == [ChinaRow("АНЯНГ ТОРГОВЫЙ ЦЕНТР PPH BABY B305 CUI BING", "2606-M1001-052", 5880.0),
                         ChinaRow("ANYANG MERSEVSI PIJAMA", "2606-M0902-015", 48972.0)]


def test_china_only_file_and_china_errors(tmp_path, book):
    res = parse_submission(two_sheet_form(tmp_path, [], [("X SHOES", 123, 500)], china_title="china"), book)
    assert res.errors == [] and res.rows == [] and res.china == [ChinaRow("X SHOES", "123", 500.0)]
    res = parse_submission(two_sheet_form(tmp_path, [], [("X SHOES", "A-1", "abc"), (None, "A-2", 10)]), book)
    assert res.errors == ["China, 2-qator (X SHOES): yuan son emas", "China, 3-qator: ta'minotchi bo'sh"]


def test_old_form_without_china_sheet_still_parses(tmp_path, book):
    res = parse_submission(form(tmp_path, [("Aqida kids P-11", 1000, "Zakup", "", "")]), book)
    assert res.errors == [] and len(res.rows) == 1 and res.china == []


def test_china_rows_match_old_xitoy_tab():
    now = dt.datetime(2026, 12, 3, 9, 30)
    rows = make_china_rows("newborn", [ChinaRow("ANYANG MERSEVSI PIJAMA", "2606-M0902-015", 48972.0)], now, "Ali",
                           rate=6.615)
    assert CHINA_HEADER[:11] == ["Day", "Supplier Uz", "Invoice", "Yuan", "USD", "Status", "Payment Day",
                                 "Payment day", "Sezon", "Zakupshik", "Prioritet"]
    assert rows == [["3-December", "ANYANG MERSEVSI PIJAMA", "2606-M0902-015", 48972.0, 7403.17, "", "", "", "",
                     "NewBorn", "", "2026-12-03", "Ali, 2026-12-03 09:30"]]
    assert CHINA_HEADER[CHINA_DEPT_COL - 1] == "Zakupshik" and CHINA_HEADER[CHINA_DATE_KEY_COL - 1] == "Bot: date"


def test_china_color_rules():
    reqs = color_rule_requests(7, CHINA_COLOR_RULES)
    invoice = reqs[0]["addConditionalFormatRule"]["rule"]
    assert invoice["booleanRule"]["condition"] == {"type": "NOT_BLANK"}
    assert invoice["ranges"][0]["startColumnIndex"] == 2  # column C
    unpaid = reqs[1]["addConditionalFormatRule"]["rule"]["booleanRule"]
    assert unpaid["condition"]["values"][0]["userEnteredValue"] == "Не оплачено"
    assert unpaid["format"]["backgroundColor"] == {"red": 1.0, "green": 0.0, "blue": 0.0}


def test_yuan_to_usd_matches_old_xitoy_tab():
    # pairs from the old sheet: the default rate reproduces finance's USD figures
    for yuan, usd in [(5880, 889), (8022, 1213), (80000, 12094), (46650, 7052), (23250, 3515)]:
        assert round(to_usd(yuan, DEFAULT_RATE)) == usd
    assert to_usd(1000, None) == ""  # no usable rate: USD stays blank
    assert parse_rate(7.1) == 7.1 and parse_rate("6,615") == 6.615
    assert parse_rate("") is None and parse_rate(0) is None and parse_rate("abc") is None


def test_old_rows_are_every_earlier_day_but_not_hand_typed_rows():
    keys = ["", "Bot: date", "2026-12-03", "2026-12-03", "2026-12-04", "", "2026-11-14", "2026-12-04"]
    assert old_rows(keys, "2026-12-04") == [3, 4, 7]  # rows 6 (no key: typed by hand) and today's stay
    assert old_rows(keys[:2], "2026-12-04") == []
