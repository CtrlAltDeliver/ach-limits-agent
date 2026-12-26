"""No test calls Claude: each one supplies the answer Claude would have given."""
from datetime import date
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from limits_agent import report
from limits_agent.compute import CREDIT, DEBIT, Reading, Txn, compare, compute, review
from limits_agent.read import (apply_layout, apply_pages, load_sheets, parse_amount, read_application, read_customer,
                               read_file, sample, type_application)

AR = [(6, 1000), (7, 400), (7, 100), (7, 400), (7, 300), (14, 100), (17, 300), (23, 600), (27, 100), (29, 900), (31, 200)]
AP = [(6, 50), (7, 150), (7, 100), (14, 40), (31, 60)]


def january(rows, direction):
    return [Txn(date(2025, 1, d), Decimal(a), direction, "example") for d, a in rows]


def layout(**changes):
    sheet = dict(sheet="data", use=True, first_row=2, date_column=1, date_format="%Y-%m-%d", amount_column=2,
                 decimal_separator=".", direction_from="sign", positive_is="debit", debit_column=None,
                 credit_column=None, direction_column=None, debit_values=[], credit_values=[], exclude=[])
    return {"sheets": [sheet | changes], "notes": []}


def line(amount, flow="in", kind="debit", day="2026-05-01"):
    return dict(date=day, description="X", amount=amount, flow=flow, kind=kind)


def page(lines, money_in, money_out, unclear=()):
    return dict(transactions=lines, printed_totals=[dict(money_in=money_in, money_out=money_out)], unclear=list(unclear))


def test_worked_example():
    limits = compute(january(AR, DEBIT) + january(AP, CREDIT))
    assert [x.actual for x in limits] == [4400, 400, 1000, 1200, 400, 80, 150, 250]
    assert [x.recommended for x in limits] == [4840, 440, 1100, 1320, 440, 88, 165, 275]


def test_monthly_volume_uses_the_highest_month():
    txns = [Txn(date(2026, m, 3), Decimal(a), DEBIT, "") for m, a in ((1, 100), (2, 900), (3, 200))]
    assert compute(txns)[0].actual == 900


def test_results_against_the_application():
    limits = compute(january(AR, DEBIT) + january(AP, CREDIT))
    asked = {(DEBIT, "Monthly volume"): 4399, (DEBIT, "Average transaction"): 400, (DEBIT, "Maximum transaction"): 1100,
             (DEBIT, "Maximum daily volume"): 9000}
    results = [x.result for x in compare(limits, {k: Decimal(v) for k, v in asked.items()})]
    assert results[:5] == ["Too low", "Buffer too small", "OK", "Far above the data", "Not on the application"]


@pytest.mark.parametrize("text, sep, want", [("$1,234.50", ".", "1234.50"), ("(40.00)", ".", "-40"), ("40.00-", ".", "-40"),
                                             ("1.234,56 €", ",", "1234.56"), (12.1, ".", "12.10")])
def test_amounts(text, sep, want):
    assert parse_amount(text, sep) == Decimal(want)


def test_sign_and_excluded_rows():
    rows = [["d", "a", "s"], ["2026-01-02", "50", "ok"], ["2026-01-03", "-20", "ok"], ["2026-01-04", "999", "failed"]]
    r = apply_layout("f.csv", {"data": rows}, layout(exclude=[dict(column=3, values=["failed"], reason="Failed")]))
    assert [(t.direction, t.amount) for t in r.txns] == [(DEBIT, 50), (CREDIT, 20)]
    assert r.left_out[0][1:4] == ("Failed", 1, 999) and not r.problems


def test_two_amount_columns():
    rows = [["d", "in", "out"], ["2026-01-02", "50", ""], ["2026-01-03", "", "20"]]
    r = apply_layout("f.csv", {"data": rows}, layout(direction_from="two_columns", debit_column=2, credit_column=3))
    assert [(t.direction, t.amount) for t in r.txns] == [(DEBIT, 50), (CREDIT, 20)]


def test_wrong_layout_is_reported_not_guessed():
    rows = [["d", "a", "t"]] + [["2026-01-02", "50", "NEW"]] * 5
    r = apply_layout("f.csv", {"data": rows}, layout(direction_from="values", direction_column=3, debit_values=["SALE"]))
    assert not r.txns and "5 row(s) could not be read" in r.problems[0]
    r = apply_layout("f.csv", {"data": rows}, layout(date_format="%d/%m/%Y", direction_from="all_debit"))
    assert not r.txns and r.problems


def test_statement_must_match_its_printed_totals():
    lines = [line("100.00"), line("30.00", "out", "credit"), line("5.00", "out", "other")]
    good = apply_pages("s.pdf", [page(lines, "100.00", "35.00")])
    assert not good.problems and len(good.txns) == 2
    assert "adds up to $100 but the statement prints $190" in apply_pages("s.pdf", [page(lines, "190.00", "35.00")]).problems[0]
    assert "no printed total" in apply_pages("s.pdf", [page(lines, None, "35.00")]).problems[0]
    assert "unclear" in apply_pages("s.pdf", [page(lines, "100.00", "35.00", ["line 2 is smudged"])]).problems[0]


def test_review_catches_repeated_files_missing_months_and_no_refunds():
    txns = [Txn(date(2026, m, 1), Decimal(10), DEBIT, "") for m in (1, 2, 4)]
    problems, _ = review([Reading("a.csv", "", txns), Reading("b.pdf", "", list(txns))], txns * 2)
    text = " ".join(problems)
    assert "same transactions twice" in text and "3 of the 4 months" in text and "No Credit (AP)" in text
    assert "Only 1 month" in review([], january(AR, DEBIT))[0][0]


def test_sample_shows_rare_types_and_stays_small():
    rows = [["type", "n"]] + [["SALE", i] for i in range(20000)]
    rows[9000][0] = "RFND"
    s = sample(rows)
    assert 9001 in s["rows"] and len(s["rows"]) < 60 and s["value_counts"]["column 1"]["RFND"] == 1


def test_saved_reading_is_reused_until_the_file_changes(tmp_path):
    class Fake:
        calls = 0

        def layout(self, samples):
            self.calls += 1
            return layout()
    path, claude = tmp_path / "f.csv", Fake()
    path.write_text("d,a\n2026-01-02,50\n")
    for _ in range(2):
        assert len(read_file(path, claude, tmp_path / "saved").txns) == 1
    assert claude.calls == 1
    path.write_text("d,a\n2026-01-02,60\n")
    read_file(path, claude, tmp_path / "saved")
    assert claude.calls == 2


def test_csv_separator_and_excel_are_read(tmp_path):
    (tmp_path / "a.csv").write_text("d;a\n2026-01-02;1,50\n")
    assert load_sheets(tmp_path / "a.csv")["data"][1] == ["2026-01-02", "1,50"]
    wb = Workbook()
    wb.active.append(["x", 1])
    wb.save(tmp_path / "b.xlsx")
    assert load_sheets(tmp_path / "b.xlsx") == {"Sheet": [["x", 1]]}


def test_report_warns_and_never_runs_customer_text(tmp_path):
    txns = january(AR, DEBIT) + january(AP, CREDIT)
    readings = [Reading("a.csv", "", txns, [("a.csv", "Failed", 1, Decimal(5), "=HYPERLINK(1)")])]
    limits = compare(compute(txns), {(DEBIT, "Monthly volume"): Decimal(10)})
    report.write(tmp_path / "r.xlsx", "C", limits, readings, txns, ["fix me"], [])
    wb = load_workbook(tmp_path / "r.xlsx")
    assert wb["Limits"]["A2"].value.startswith("Do not use yet") and wb["Limits"]["D5"].value == 4840
    assert wb["Left out"]["E2"].data_type == "s"
    text = report.email("C", limits, ["fix me"])
    assert "need a closer look" in text and "$10 on the application, $4,840 recommended" in text


def test_application_can_be_typed_read_from_a_pdf_or_left_out(tmp_path):
    assert read_application(tmp_path, None, tmp_path) == ({}, [])
    typed = iter(["1,000", "oops", "50", "", "", "", "", "", "$25"])
    type_application(tmp_path, ask=lambda prompt: next(typed))
    want = {(DEBIT, "Monthly volume"): 1000, (DEBIT, "Average transaction"): 50, (CREDIT, "Maximum daily volume"): 25}
    assert read_application(tmp_path, None, tmp_path) == (want, [])
    with pytest.raises(ValueError, match="already exists"):
        type_application(tmp_path)

    (tmp_path / "application.csv").unlink()
    (tmp_path / "application.pdf").write_bytes(b"form")
    blank = dict.fromkeys(["monthly_volume", "average_transaction", "maximum_transaction", "maximum_daily_volume"])

    class Fake:
        def application(self, data, media_type):
            return {"debit": blank | {"monthly_volume": "1000.00"}, "credit": blank}
    found, notes = read_application(tmp_path, Fake(), tmp_path / "saved")
    assert found == {(DEBIT, "Monthly volume"): 1000} and "1 of the 8" in notes[0]
    with pytest.raises(ValueError, match="no customer files"):  # the application is never read as transactions
        read_customer(tmp_path, None, tmp_path / "saved")
