"""bench/score.py: how a mark is matched to a planted error, on a made-up key."""
import importlib.util
import json
from pathlib import Path

_P = Path(__file__).resolve().parents[1] / "proofread" / "bench" / "score.py"
_spec = importlib.util.spec_from_file_location("proofread_score", _P)
score = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(score)

TEXT = ("1.\tThe Suplier shall deliver.\n"
        "2.\tSubject to clause 9, the Buyer pays.\n"
        "4.\tThe Buyer may terminate.\n")
KEY = {"document": "x", "errors": [
    {"id": "E01", "category": "typo", "as_written": "The Suplier shall", "correct": "The Supplier shall", "position": "early"},
    {"id": "E02", "category": "cross-reference", "as_written": "Subject to clause 9", "correct": "Subject to clause 3", "position": "middle"},
    {"id": "E03", "category": "numbering", "as_written": "4.\tThe Buyer may", "correct": "3.\tThe Buyer may", "position": "late"},
    {"id": "E04", "category": "typo", "as_written": "not in the text", "correct": "", "position": "late"},
]}


def _run(tmp_path, findings, code=()):
    d = tmp_path / "run"
    d.mkdir()
    (d / "text.txt").write_text(TEXT, encoding="utf-8")
    (d / "result.json").write_text(json.dumps({
        "run": "run", "variant": "whole", "model": "opus", "effort": "medium", "complete": True,
        "usage": {"total": 100, "output": 10}, "findings": list(findings), "code": list(code)}), encoding="utf-8")
    return d


def mark(quote, source="reader"):
    s = TEXT.index(quote)
    return {"quote": quote, "start": s, "end": s + len(quote), "source": source, "fix": "", "note": ""}


def test_overlap_and_same_line_and_extras(tmp_path):
    run = _run(tmp_path, [mark("Suplier"), mark("the Buyer pays"), mark("may terminate")],
               code=[mark("4.", source="code")])
    s = score.score_run(run, KEY)
    assert s["planted"] == 3 and s["unlocated_key_items"] == ["E04"]
    # the cross-reference error is caught by a mark on its line; the numbering one too
    assert s["readers"]["caught"] == 3 and s["readers"]["extras"] == 0
    assert s["code"]["caught"] == 1 and s["merged"]["caught"] == 3


def test_a_language_error_needs_an_overlap(tmp_path):
    run = _run(tmp_path, [mark("shall deliver")])
    s = score.score_run(run, KEY)
    assert s["readers"]["caught"] == 1   # "shall" overlaps "The Suplier shall"
    run2 = tmp_path / "b"
    run2.mkdir()
    (run2 / "text.txt").write_text(TEXT, encoding="utf-8")
    (run2 / "result.json").write_text(json.dumps({
        "run": "b", "variant": "whole", "model": "opus", "effort": "medium", "complete": True,
        "usage": {}, "findings": [mark("deliver.")], "code": []}), encoding="utf-8")
    s2 = score.score_run(run2, KEY)
    assert s2["readers"]["caught"] == 0 and s2["readers"]["extras"] == 1


def test_one_long_mark_claims_one_planted_error(tmp_path):
    whole = {"quote": TEXT, "start": 0, "end": len(TEXT), "source": "reader", "fix": "", "note": ""}
    s = score.score_run(_run(tmp_path, [whole]), KEY)
    assert s["readers"]["caught"] == 1


def test_unplaced_marks_are_extras(tmp_path):
    run = _run(tmp_path, [{"quote": "zzz", "start": None, "end": None, "source": "reader"}])
    s = score.score_run(run, KEY)
    assert s["readers"]["caught"] == 0 and s["readers"]["extras"] == 1


PAIRS = ("1.\tThe fee is £5,000 and the deposit was paid on 3 May.\n"
         "2.\tTerms.\n"
         "3.\tThe fee of £5,500 is due; the deposit was paid on 4 May.\n")
PAIR_KEY = {"document": "y", "errors": [
    {"id": "E10", "category": "consistency", "as_written": "£5,500", "correct": "£5,000", "position": "late"},
    {"id": "E11", "category": "consistency", "as_written": "4 May", "correct": "3 May", "position": "late"},
]}


def test_a_mark_on_the_other_half_of_a_pair_that_names_the_planted_half(tmp_path):
    # 2026-10-25: the reader marked the first half of each pair and said where the second is. The
    # same-line rule gave the date's credit to the fee's mark, and counted the date's mark extra.
    def m(quote, note):
        s = PAIRS.index(quote)
        return {"quote": quote, "start": s, "end": s + len(quote), "source": "reader", "fix": "",
                "category": "consistency", "note": note}
    d = tmp_path / "pairs"
    d.mkdir()
    (d / "text.txt").write_text(PAIRS, encoding="utf-8")
    (d / "result.json").write_text(json.dumps({
        "run": "pairs", "variant": "whole", "model": "opus", "effort": "medium", "complete": True,
        "usage": {}, "code": [],
        "findings": [m("£5,000", "Clause 3 gives £5,500."), m("3 May", "Clause 3 gives 4 May.")]}),
        encoding="utf-8")
    s = score.score_run(d, PAIR_KEY)
    assert s["readers"]["caught"] == 2 and s["readers"]["extras"] == 0
    assert score.names("see paragraph 4.1 of Schedule 6", "schedule 6", (4, 1))
    assert not score.names("see clause 4.1", "schedule 6", (4, 1))
    assert not score.names("see clause 4.12", "body", (4, 1)) and not score.names("£56", "body", (56,))
