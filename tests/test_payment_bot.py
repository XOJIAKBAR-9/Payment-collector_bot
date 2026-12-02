import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))

from openpyxl import Workbook

from db import Database
from excel_io import build_template, parse_amount, parse_submission
from sheets import contiguous_groups


def save(tmp_path, rows, header=("Supplier", "Amount (USD)", "Comment")):
    wb = Workbook()
    ws = wb.active
    if header:
        ws.append(list(header))
    for r in rows:
        ws.append(list(r))
    p = tmp_path / "f.xlsx"
    wb.save(p)
    return p


def test_parse_amount():
    assert parse_amount(1200) == 1200.0
    assert parse_amount("1 200,50") == 1200.5
    assert parse_amount("$1,200.50") == 1200.5
    assert parse_amount("abc") is None
    assert parse_amount(None) is None
    assert parse_amount(True) is None


def test_parse_submission_ok(tmp_path):
    p = save(tmp_path, [("Acme", 1000, "urgent"), (None, None, None), ("Beta", "250,5", None)])
    rows, errors = parse_submission(p)
    assert errors == []
    assert [(r.supplier, r.amount, r.comment) for r in rows] == [("Acme", 1000.0, "urgent"), ("Beta", 250.5, "")]


def test_parse_submission_errors(tmp_path):
    p = save(tmp_path, [("Acme", "lots", ""), ("", 50, ""), ("Neg", -5, "")])
    rows, errors = parse_submission(p)
    assert rows == []
    assert len(errors) == 3 and "Row 2" in errors[0]


def test_parse_submission_russian_header_and_missing_header(tmp_path):
    rows, errors = parse_submission(save(tmp_path, [("ООО Ромашка", 300)], header=("Поставщик", "Сумма")))
    assert errors == [] and rows[0].amount == 300.0
    _, errors = parse_submission(save(tmp_path, [("x", 1)], header=("foo", "bar")))
    assert errors and "Header" in errors[0]


def test_template_roundtrip(tmp_path):
    p = tmp_path / "t.xlsx"
    p.write_bytes(build_template())
    assert parse_submission(p) == ([], [])


def test_db_limits_and_managers(tmp_path):
    db = Database(tmp_path / "x.db")
    db.add_manager(1, "boys", "Ann")
    assert db.department_of(1) == "boys" and db.managers_of("boys") == [1]
    db.set_limit("2026-12-02", "boys", 10000)
    db.set_limit("2026-12-02", "boys", 9000)
    assert db.get_limit("2026-12-02", "boys") == 9000
    assert db.get_limit("2026-12-03", "boys") is None
    db.save_submission("2026-12-02", "boys", 500, 1, "t", 2)
    assert db.get_submission("2026-12-02", "boys") == (500, 2, "t")
    assert db.remove_manager(1) and db.department_of(1) is None


def test_contiguous_groups():
    assert contiguous_groups([9, 3, 4, 5]) == [(3, 5), (9, 9)]
    assert contiguous_groups([]) == []
