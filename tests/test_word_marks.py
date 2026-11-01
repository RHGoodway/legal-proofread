"""word_marks.py: planning the marks for the Word copy, tested without Word."""
import importlib.util
from pathlib import Path

_P = Path(__file__).resolve().parents[1] / "proofread" / "scripts" / "word_marks.py"
_spec = importlib.util.spec_from_file_location("proofread_word_marks", _P)
wm = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(wm)


def change(was, fix):
    a, b, new = wm.edit_region(was, fix)
    return was[a:b], new, was[:a] + new + was[b:]


def test_a_wrong_word_is_replaced_whole():
    assert change("goods form the Warehouse", "goods from the Warehouse")[:2] == ("form", "from")
    assert change("Their is no further", "There is no further")[:2] == ("Their", "There")


def test_a_doubled_word_is_deleted_without_touching_the_next():
    was, new, result = change("on the the Buyer", "on the Buyer")
    assert result == "on the Buyer" and "Buyer" not in was


def test_a_missing_word_and_a_missing_full_stop():
    assert change("asking the Company investigate", "asking the Company to investigate")[2] == \
        "asking the Company to investigate"
    assert change("personal knowledge\nI believe", "personal knowledge.\nI believe")[2] == \
        "personal knowledge.\nI believe"


def test_curly_and_straight_quotes_are_not_an_edit():
    was = "the Buyer\u2019s \u201cOrder\u201d shall"
    a, b, new = wm.edit_region(was, "the Buyer's \"Order\" shall state")
    assert was[a:b] == "" and new == " state" or was[:a] + new + was[b:] == was + " state"


def test_the_documents_tab_is_never_part_of_an_edit():
    # The reader is shown a tab as a space, so its fix has a space where the text has a tab.
    was, new, result = change("9.5\tWhere any Goods are rejected", "9.4 Where any Goods are rejected")
    assert (was, new) == ("9.5", "9.4") and result == "9.4\tWhere any Goods are rejected"
    was, new, result = change("(c)\tan administrator", "(d) an administrator")
    assert result == "(d)\tan administrator"
    a, b, new = wm.edit_region("19.6\tby clause 9.2", "19.6 by clause 9.2")
    assert a == b and new == ""   # whitespace only: nothing to change
    text = "1.\tThe Buyer\u2019s order.\n2.\tNext."
    ops = wm.plan(text, [{"source": "reader", "quote": "1. The Buyer's order.", "fix": "1. The Buyer's order.",
                          "note": "", "start": 0, "end": len("1.\tThe Buyer\u2019s order.")}], [])
    assert ops == []   # a "fix" that changes nothing is not marked at all


def test_find_text_uses_words_codes():
    assert wm.find_text("19.6\tby clause ^2\nnext") == "19.6^tby clause ^^2^pnext"


def test_plan_orders_from_the_end_and_counts_occurrences():
    text = "1.\tThe Buyer shall pay.\n2.\tThe Buyer shall pay late.\n3.\tThe Suplier shall deliver."
    s1 = text.index("The Buyer shall pay late")
    s2 = text.index("Suplier")
    findings = [
        {"source": "reader", "quote": "The Buyer shall pay late", "fix": "The Buyer shall pay on time",
         "note": "", "start": s1, "end": s1 + len("The Buyer shall pay late")},
        {"source": "reader", "quote": "Suplier", "fix": "Supplier", "note": "", "start": s2, "end": s2 + 7},
        {"source": "reader", "quote": "nowhere", "fix": "x", "note": "", "start": None, "end": None},
    ]
    code = [{"source": "code", "quote": "2.", "fix": "", "note": "2 follows 1", "start": text.index("2."),
             "end": text.index("2.") + 2}]
    ops = wm.plan(text, findings, code)
    assert [o["kind"] for o in ops] == ["edit", "edit", "comment", "skip"]
    late = ops[1]
    assert late["search"] == "The Buyer shall pay late" and late["nth"] == 0
    assert ops[2]["comment"] == "Check: 2 follows 1"


def test_a_code_check_collect_flagged_as_a_repeat_is_left_out():
    # collect.py decides once whether a check repeats a reader's mark; the Word copy reads the flag.
    text = "within six (9) months; and ten (14) days."
    r = text.index("six (9)")
    c1, c2 = text.index("six (9)"), text.index("ten (14)")
    findings = [{"source": "reader", "quote": "six (9) months", "fix": "", "note": "Words and figure differ.",
                 "start": r, "end": r + len("six (9) months")}]
    code = [{"source": "code", "quote": "six (9)", "fix": "", "note": "six and 9 differ", "start": c1, "end": c1 + 7,
             "repeats": True},
            {"source": "code", "quote": "ten (14)", "fix": "", "note": "ten and 14 differ", "start": c2, "end": c2 + 8,
             "repeats": False}]
    comments = [o["comment"] for o in wm.plan(text, findings, code)]
    assert comments == ["Check: ten and 14 differ", "Words and figure differ."]


def test_a_repeated_phrase_is_found_by_its_occurrence_and_its_count_kept():
    text = "The Buyer shall pay. The Buyer shall pay."
    s = text.rindex("The Buyer shall pay")
    ops = wm.plan(text, [{"source": "reader", "quote": "The Buyer shall pay", "fix": "The Buyer must pay",
                          "note": "", "start": s, "end": s + 19}], [])
    assert (ops[0]["nth"], ops[0]["total"]) == (1, 2)
    assert ops[0]["search"][ops[0]["edit"][0]:ops[0]["edit"][1]] == "shall"


def test_a_mark_with_no_fix_becomes_a_comment():
    text = "The figure is \u00a3241,600 here."
    s = text.index("\u00a3241,600")
    ops = wm.plan(text, [{"source": "reader", "quote": "\u00a3241,600", "fix": "", "start": s, "end": s + 8,
                          "note": "Paragraph 52 gives \u00a3214,600."}], [])
    assert ops[0]["kind"] == "comment" and ops[0]["comment"] == "Paragraph 52 gives \u00a3214,600."


def _gen(text, *numbers):
    """Where each of these numbers sits at a line start, as prepare.py records Word's own numbers."""
    out = []
    for n in numbers:
        i = text.index("\n" + n + " ") + 1 if not text.startswith(n + " ") else 0
        out.append([i, i + len(n)])
    return out


def test_a_number_word_generates_is_never_searched_for():
    # 2026-10-25: document-reader puts a space after a number Word generates, and Word's own text
    # does not hold the number at all. Its occurrence is counted in Word's text.
    text = "1.1 by clause 9.2 the Seller.\n19.6 by clause 9.2 the Seller pays.\n"
    labels = _gen(text, "1.1", "19.6")
    s = text.index("19.6")
    q = "19.6 by clause 9.2 the Seller"
    op = wm.plan(text, [{"source": "reader", "quote": q, "fix": "19.6 by clause 9.3 the Seller", "note": "",
                         "start": s, "end": s + len(q)}], [], labels)[0]
    assert (op["search"], op["nth"], op["total"]) == ("by clause 9.2 the Seller", 1, 2)
    assert op["search"][op["edit"][0]:op["edit"][1]] == "9.2" and op["edit"][2] == "9.3"
    # a fix to the generated number itself is not typed over: it is said in a comment
    op = wm.plan(text, [{"source": "reader", "quote": q, "fix": "19.5 by clause 9.2 the Seller", "note": "",
                         "start": s, "end": s + len(q)}], [], labels)[0]
    assert op["kind"] == "comment" and op["comment"].startswith("Numbering: should read 19.5")
    assert op["search"] == "by clause 9.2 the Seller" and op["edit"] is None
    # a code check on the generated number sits on the words of its paragraph
    op = wm.plan(text, [], [{"source": "code", "quote": "19.6", "fix": "", "note": "19.6 follows 1.1",
                             "start": s, "end": s + 4}], labels)[0]
    assert op["search"] == "by clause 9.2 the Seller pays." and op["comment"] == "Check: 19.6 follows 1.1"


def test_an_edit_in_a_table_is_searched_for_in_its_own_cell():
    # Word's Find does not cross from one cell to the next; the run's text ends each cell with a line.
    text = "Name\nPriya Naidoo-Clarke\n24,000\n15 per cent\nTotal\n"
    q = "Priya Naidoo-Clarke\n24,000\n15 per cent"
    s = text.index(q)
    op = wm.plan(text, [{"source": "reader", "quote": q, "fix": "Priya Naidoo-Clarke\n24,000\n16 per cent",
                         "note": "", "start": s, "end": s + len(q)}], [])[0]
    assert op["search"] == "15 per cent" and op["search"][op["edit"][0]:op["edit"][1]] == "15"
    # a comment on the same words sits on their first line
    op = wm.plan(text, [{"source": "reader", "quote": q, "fix": "", "note": "Shares do not add up.",
                         "start": s, "end": s + len(q)}], [])[0]
    assert op["search"] == "Priya Naidoo-Clarke"
    # 2026-10-25: the reader set the table out with spaces the document does not have, in its
    # quote and its fix alike; the fix is still to one cell, and the spaces are not added
    indented = "Priya Naidoo-Clarke\n  24,000\n  15 per cent"
    op = wm.plan(text, [{"source": "reader", "quote": indented, "note": "",
                         "fix": "Priya Naidoo-Clarke\n  24,000\n  20 per cent", "start": s, "end": s + len(q)}], [])[0]
    assert op["search"] == "15 per cent" and op["edit"][2] == "20" and op["text_edit"][2] == "20"


def test_a_doubled_space_the_reader_fixes_is_still_an_edit():
    text = "The Supplier shall  deliver the goods."
    q = "Supplier shall  deliver"
    s = text.index(q)
    op = wm.plan(text, [{"source": "reader", "quote": q, "fix": "Supplier shall deliver", "note": "",
                         "start": s, "end": s + len(q)}], [])[0]
    a, b, new = op["text_edit"]
    assert text[:a] + new + text[b:] == "The Supplier shall deliver the goods."


def test_a_document_with_tracked_changes_is_detected(tmp_path):
    import zipfile
    def docx(name, body):
        p = tmp_path / name
        with zipfile.ZipFile(p, "w") as z:
            z.writestr("word/document.xml", f'<w:document xmlns:w="x"><w:body>{body}</w:body></w:document>')
        return p
    assert wm.has_tracked_changes(docx("a.docx", '<w:p><w:ins w:author="A"><w:r><w:t>x</w:t></w:r></w:ins></w:p>'))
    assert not wm.has_tracked_changes(docx("b.docx", "<w:p><w:r><w:t>clean</w:t></w:r></w:p>"))


def test_a_long_quote_is_searched_round_its_edit():
    was = "word " * 80 + "teh" + " word" * 80
    a, b, new = wm.edit_region(was, was.replace("teh", "the"))
    x, y = wm.search_window(was, a, b)
    assert y - x <= wm.FIND_MAX and x <= a and b <= y


def test_every_search_fits_words_find_counting_tabs_as_two():
    # 2026-10-28: a comment on a long paragraph sent Word the whole paragraph ("String parameter
    # too long"), and a tab or paragraph mark is two characters to Find.
    line = "\t".join(["clause"] * 120)
    text = "1.\tTerms\n" + line + "\n"
    s = text.index(line)
    ops = wm.plan(text, [{"source": "reader", "quote": line, "fix": "", "note": "Too long.", "start": s,
                          "end": s + len(line)}], [])
    assert ops[0]["kind"] == "comment" and wm.find_cost(ops[0]["search"]) <= wm.FIND_MAX
    assert len(wm.find_text(ops[0]["search"])) <= wm.FIND_MAX
