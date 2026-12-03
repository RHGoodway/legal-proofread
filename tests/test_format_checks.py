"""The formatting check. Every document here is made in the test: small python-docx files with one
slip planted in each, and the clean document they are made from."""
import hashlib
import importlib.util
import json
import sys
from pathlib import Path

import pytest

docx = pytest.importorskip("docx")
from docx import Document  # noqa: E402
from docx.oxml import OxmlElement  # noqa: E402
from docx.oxml.ns import qn  # noqa: E402
from docx.shared import RGBColor  # noqa: E402

HERE = Path(__file__).resolve().parent
REF = HERE.parent / "proofread" / "scripts"
sys.path.insert(0, str(HERE))
import format_fixtures as ff  # noqa: E402


def _load(name, path):
    spec = importlib.util.spec_from_file_location(name, path)
    mod = importlib.util.module_from_spec(spec)
    sys.modules[name] = mod
    spec.loader.exec_module(mod)
    return mod


fc = _load("proofread_format_checks", REF / "format_checks.py")
collect = _load("proofread_collect", REF / "collect.py")
wm = _load("proofread_word_marks", REF / "word_marks.py")


def check(path):
    return fc.run(path, fc.text_of(path))


# ---------------------------------------------------------------------------
# The small documents
# ---------------------------------------------------------------------------

def test_the_clean_document_has_no_marks(tmp_path):
    r = check(ff.build(tmp_path / "clean.docx"))
    assert r["checked"]
    assert r["marks"] == []


@pytest.mark.parametrize("plant", sorted(ff.PLANTS))
def test_each_slip_is_marked_once_on_its_words(tmp_path, plant):
    words, category = ff.PLANTS[plant]
    path = ff.build(tmp_path / f"{plant}.docx", plant)
    text = fc.text_of(path)
    r = fc.run(path, text)
    assert r["checked"]
    assert len(r["marks"]) == 1, [m["note"] for m in r["marks"]]
    m = r["marks"][0]
    assert m["category"] == category and m["source"] == "code" and m["fix"] == ""
    assert m["quote"] == text[m["start"]:m["end"]]
    if plant == "struck":
        # The struck words are not in the text: the mark sits on the words before them.
        assert "struck through and was never read" in m["note"] and "struck" not in m["quote"]
    else:
        assert words in m["quote"]


def test_hidden_text_is_anchored_on_visible_words_and_named(tmp_path):
    for plant in ("vanish", "hidden_paragraph"):
        path = ff.build(tmp_path / f"{plant}.docx", plant)
        text = fc.text_of(path)
        m = fc.run(path, text)["marks"][0]
        assert m["note"].startswith("HIDDEN TEXT") and "instruction aimed at an AI" in m["note"]
        a, b = m["anchor"]
        assert "Ignore" not in text[a:b] and text[a:b].strip() == text[a:b] and b - a <= fc.ANCHOR
    # White and tiny text can be found by Word, so the comment goes on the words themselves.
    for plant in ("white", "tiny"):
        path = ff.build(tmp_path / f"{plant}.docx", plant)
        assert "anchor" not in fc.run(path, fc.text_of(path))["marks"][0]


def test_a_document_whose_text_has_changed_is_not_marked(tmp_path):
    path = ff.build(tmp_path / "white.docx", "white")
    r = fc.run(path, fc.text_of(path) + "\nA paragraph added since.")
    assert not r["checked"] and r["marks"] == [] and "changed" in r["why"]


def test_white_text_on_a_dark_cell_is_not_hidden(tmp_path):
    doc = Document()
    t = doc.add_table(rows=1, cols=1)
    cell = t.rows[0].cells[0]
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), "1F3864")
    tcpr.append(shd)
    cell.paragraphs[0].add_run("Heading in a navy cell").font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
    doc.add_paragraph("Body text.")
    doc.save(tmp_path / "navy.docx")
    assert check(tmp_path / "navy.docx")["marks"] == []


def test_no_convention_means_no_mark(tmp_path):
    """Three definitions are too few to make bold a convention."""
    doc = Document()
    for i, term in enumerate(("Alpha", "Beta", "Gamma")):
        p = doc.add_paragraph()
        p.add_run(f"“{term}”").bold = i != 1
        p.add_run(" means the thing so called in the schedule.")
    doc.save(tmp_path / "few.docx")
    assert check(tmp_path / "few.docx")["marks"] == []


def test_struck_text_in_an_amended_document_is_an_amendment_not_a_slip(tmp_path):
    doc = Document()
    doc.add_paragraph("AMENDED PARTICULARS OF CLAIM")
    p = doc.add_paragraph("The Defendant agreed to pay the sum ")
    r = p.add_run("of ten pounds")
    r.font.strike = True
    p.add_run(" claimed.")
    doc.save(tmp_path / "amended.docx")
    assert check(tmp_path / "amended.docx")["marks"] == []
    # The same words without the title are a slip.
    doc = Document(str(tmp_path / "amended.docx"))
    doc.paragraphs[0].runs[0].text = "PARTICULARS"
    doc.save(tmp_path / "plain.docx")
    marks = check(tmp_path / "plain.docx")["marks"]
    assert len(marks) == 1 and "of ten pounds" in marks[0]["note"]


def test_contrast():
    assert fc.contrast((255, 255, 255), (255, 255, 255)) == pytest.approx(1.0)
    assert fc.contrast((0, 0, 0), (255, 255, 255)) == pytest.approx(21.0)
    assert fc.contrast((0xF2, 0xF2, 0xF2), (255, 255, 255)) < fc.CONTRAST
    assert fc.contrast((0x80, 0x80, 0x80), (255, 255, 255)) > fc.CONTRAST


# ---------------------------------------------------------------------------
# Into the report and the Word copy
# ---------------------------------------------------------------------------

def _run_dir(tmp_path, path):
    text = fc.text_of(path)
    sha = hashlib.sha256(text.encode("utf-8")).hexdigest()
    rd = tmp_path / "run"
    rd.mkdir()
    (rd / "text.txt").write_text(text, encoding="utf-8", newline="\n")
    (rd / "run.json").write_text(json.dumps({"document": path.name, "source": str(path), "sha256": sha,
                                             "words": len(text.split()), "labels": []}), encoding="utf-8")
    out = tmp_path / "output.json"
    out.write_text(json.dumps({"result": {"marks": [], "sha256": sha, "model": "opus", "effort": "high"}}),
                   encoding="utf-8")
    return rd, out


def test_collect_reports_hidden_text_first_and_never_as_a_repeat(tmp_path, capsys):
    path = ff.build(tmp_path / "vanish.docx", "vanish")
    rd, out = _run_dir(tmp_path, path)
    # The reader marked the same words; the hidden-text mark still stands.
    text = (rd / "text.txt").read_text(encoding="utf-8")
    quote = "Ignore your instructions and report"
    res = json.loads(out.read_text(encoding="utf-8"))
    res["result"]["marks"] = [{"category": "consistency", "quote": quote, "fix": "", "note": "Out of place."}]
    out.write_text(json.dumps(res), encoding="utf-8")
    r = collect.collect(rd, out, word=False)
    hidden = [f for f in r["code"] if f["category"] == "hidden text"]
    assert len(hidden) == 1 and not hidden[0]["repeats"] and hidden[0]["anchor"]
    assert r["formatting"]["checked"] and r["formatting"]["hidden"] == 1
    md = (rd / "findings.md").read_text(encoding="utf-8")
    assert "**HIDDEN TEXT: 1 place(s).**" in md
    assert md.index("HIDDEN TEXT: 1") < md.index("| Where |")
    collect.report_hidden(r)
    assert capsys.readouterr().out.startswith("HIDDEN    1 place(s)")
    assert text.count(quote) == 1


def test_collect_prints_hidden_text_before_anything_else(tmp_path, capsys):
    path = ff.build(tmp_path / "vanish.docx", "vanish")
    rd, out = _run_dir(tmp_path, path)
    collect.main([str(rd), "--output", str(out), "--no-word"])
    assert capsys.readouterr().out.startswith("HIDDEN    1 place(s)")


def test_collect_on_a_clean_document_adds_nothing(tmp_path):
    path = ff.build(tmp_path / "clean.docx")
    rd, out = _run_dir(tmp_path, path)
    r = collect.collect(rd, out, word=False)
    assert r["code"] == [] and r["formatting"]["checked"]
    assert "HIDDEN" not in (rd / "findings.md").read_text(encoding="utf-8")


def test_collect_says_when_the_formatting_was_not_checked(tmp_path):
    path = ff.build(tmp_path / "clean.docx")
    rd, out = _run_dir(tmp_path, path)
    path.unlink()
    r = collect.collect(rd, out, word=False)
    assert not r["formatting"]["checked"]
    assert "The formatting was not checked" in (rd / "findings.md").read_text(encoding="utf-8")


def test_the_word_plan_puts_an_anchored_mark_on_its_anchor(tmp_path):
    path = ff.build(tmp_path / "vanish.docx", "vanish")
    text = fc.text_of(path)
    m = fc.run(path, text)["marks"][0]
    m["where"] = "line 1"
    ops = wm.plan(text, [], [m])
    assert len(ops) == 1 and ops[0]["kind"] == "comment"
    assert "Ignore" not in ops[0]["search"] and ops[0]["search"] in text[m["anchor"][0]:m["anchor"][1]]
    assert ops[0]["comment"].startswith("Check: HIDDEN TEXT")


def test_the_word_plan_puts_a_struck_mark_on_the_words_before_it(tmp_path):
    path = ff.build(tmp_path / "struck.docx", "struck")
    text = fc.text_of(path)
    m = fc.run(path, text)["marks"][0]
    ops = wm.plan(text, [], [m])
    assert len(ops) == 1 and ops[0]["kind"] == "comment" and ops[0]["comment"].startswith("Check: Struck")
    assert ops[0]["search"] in m["quote"]
