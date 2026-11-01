"""The deterministic checks. Samples are written here, never taken from a test set's documents."""
import importlib.util
from pathlib import Path

_P = Path(__file__).resolve().parents[1] / "proofread" / "scripts" / "checks.py"
_spec = importlib.util.spec_from_file_location("proofread_checks", _P)
checks = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(checks)


CLEAN = "\n".join([
    "SUPPLY AGREEMENT",
    "This agreement is made between Alder Fittings Limited (the \"Supplier\") and Brook Retail Limited (the \"Buyer\").",
    "1.\tDefinitions",
    "1.1\t\"Delivery Date\" means the date set out in the Order.",
    "1.2\t\"Order\" means an order placed under clause 3.1.",
    "2.\tSupply",
    "2.1\tThe Supplier shall deliver the goods on the Delivery Date.",
    "2.2\tThe Buyer shall pay within thirty (30) days, subject to clause 4.1.",
    "3.\tOrders",
    "3.1\tThe Buyer may place an Order at any time. Each Order shall state:",
    "(a)\tthe quantity;",
    "(b)\tthe price; and",
    "(c)\tthe Delivery Date.",
    "3.2\tThe price is \u00a312,500 (twelve thousand five hundred pounds).",
    "4.\tPayment",
    "4.1\tPayment is due on Monday 2 March 2026, as set out in clause 3.2 above.",
    "SCHEDULE 1",
    "1.\tThe goods are listed in paragraph 2 below.",
    "2.\tBrass fittings.",
])


def notes(text):
    return [(f["category"], f["note"]) for f in checks.run(text)]


def test_clean_text_has_no_findings():
    assert checks.run(CLEAN) == []


def test_numbering_gap_and_duplicate():
    t = CLEAN.replace("3.2\tThe price", "3.4\tThe price").replace("4.\tPayment", "2.\tPayment")
    n = notes(t)
    assert any("3.4 follows 3.1" in x for _, x in n)
    assert any("2 is used twice" in x for _, x in n)


def test_lettered_list_skips_and_repeats():
    t = CLEAN.replace("(b)\tthe price", "(c)\tthe price")
    n = notes(t)
    assert any("(c) under 3.1" in x and "expected (b)" in x for _, x in n)
    assert any("(c) is used twice" in x for _, x in n)


def test_roman_list_under_a_letter():
    t = "1.1\tThe Supplier shall:\n(a)\tdeliver:\n(i)\tthe goods;\n(iii)\tthe manuals; and\n(b)\tinvoice."
    n = notes(t)
    assert any("(iii)" in x and "expected (ii)" in x for _, x in n)
    assert not any("(b)" in x for _, x in n)


def test_letter_i_after_h_is_a_letter():
    labels = "abcdefghij"
    t = "1.1\tList:\n" + "\n".join(f"({c})\titem;" for c in labels)
    assert notes(t) == []


def test_amounts_in_words_and_figures():
    t = CLEAN.replace("thirty (30) days", "thirty (31) days").replace(
        "\u00a312,500 (twelve thousand five hundred pounds)", "\u00a312,500 (twelve thousand pounds)")
    n = notes(t)
    assert any("thirty" in x and "31" in x for _, x in n)
    assert any("12,500" in x and "twelve thousand pounds" in x for _, x in n)


def test_weekday_and_impossible_date():
    t = CLEAN.replace("Monday 2 March 2026", "Tuesday 2 March 2026") + "\nSigned on 31 April 2026."
    n = notes(t)
    assert any("was a Monday, not a Tuesday" in x for _, x in n)
    assert any("April 2026 has no day 31" in x for _, x in n)


def test_a_date_at_the_start_of_a_line_is_not_a_clause():
    t = "1.\tChronology\n1 March 2026 The order was placed.\n2.\tNext"
    assert notes(t) == []


def test_a_reference_at_the_start_of_a_table_cell_is_not_a_clause():
    # A schedule's column of paragraph references was once read as clause 3, eight times.
    t = CLEAN + "\nSCHEDULE 2\n1.\tWarranties\nParagraph\n3.1(a)\n3.1(b)\n2.\tLimits"
    assert notes(t) == []
    assert notes("1.\tFirst\n2. Second\n3.\tThird") == []


def test_every_finding_points_at_its_own_words():
    t = CLEAN.replace("3.2\tThe price", "3.4\tThe price").replace("thirty (30)", "thirty (31)")
    for f in checks.run(t):
        assert t[f["start"]:f["end"]] == f["quote"]


def test_only_the_kept_checks_run():
    # Numbering, amounts and weekdays are checked; references, defined terms, repeated words,
    # spacing and brackets are not checked by code.
    t = (CLEAN.replace("subject to clause 4.1", "subject to clause 4.9")
              .replace("deliver the goods", "deliver the the goods")
              .replace("the price; and", "the price ; and")
              .replace("The Supplier shall deliver", "The Suplier shall deliver"))
    assert checks.run(t) == []
