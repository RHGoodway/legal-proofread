"""prepare.py and collect.py: the text the reader gets and the generated script."""
import hashlib
import importlib.util
import json
from pathlib import Path

import pytest

REF = Path(__file__).resolve().parents[1] / "proofread" / "scripts"


def _load(name):
    spec = importlib.util.spec_from_file_location(f"proofread_{name}", REF / f"{name}.py")
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


prepare = _load("prepare")
collect = _load("collect")


@pytest.fixture(autouse=True)
def reader_installed(tmp_path, monkeypatch):
    """The reader and skill installed for a stand-in user, and no project copy in the working folder:
    no test touches the real ~/.claude."""
    monkeypatch.setattr(prepare, "AGENTS_HOME", tmp_path / "home-agents")
    monkeypatch.setattr(prepare, "SKILLS_HOME", tmp_path / "home-skills")
    monkeypatch.chdir(tmp_path)
    prepare.install()


def test_the_reader_must_be_installed_as_written(tmp_path):
    # No run without the agent type, and never the Workflow's own reader in its place.
    doc = tmp_path / "a.md"
    doc.write_text("Text.\n", encoding="utf-8")
    installed = prepare.AGENTS_HOME / "legal-proofreader.md"
    installed.write_text(installed.read_text(encoding="utf-8") + "Also browse the web.\n", encoding="utf-8")
    with pytest.raises(SystemExit, match="not this skill's reader"):
        prepare.prepare(doc, runs=tmp_path / "runs")
    installed.unlink()
    with pytest.raises(SystemExit, match="not installed"):
        prepare.prepare(doc, runs=tmp_path / "runs")
    prepare.install()
    project = tmp_path / ".claude" / "agents"
    project.mkdir(parents=True)
    (project / "legal-proofreader.md").write_text("---\nname: legal-proofreader\ntools: Read\n---\n", encoding="utf-8")
    with pytest.raises(SystemExit, match="Remove that copy"):
        prepare.prepare(doc, runs=tmp_path / "runs")
    (project / "legal-proofreader.md").unlink()
    data = _data((prepare.prepare(doc, runs=tmp_path / "runs") / "workflow.js").read_text(encoding="utf-8"))
    assert data["agentType"] == "legal-proofreader"


def test_the_readers_definition_allows_nothing_but_its_reply():
    head = (REF.parent / "agents" / "legal-proofreader.md").read_text(encoding="utf-8").split("---")[1]
    fields = dict(l.split(":", 1) for l in head.strip().splitlines())
    assert fields["name"].strip() == prepare.READER
    assert fields["tools"].strip() == "StructuredOutput"
    assert fields["mcpServers"].strip() == "[]" and fields["omitClaudeMd"].strip() == "true"
    assert "model" not in fields and "effort" not in fields   # prepare.py holds them


def _data(js: str) -> dict:
    line = next(l for l in js.splitlines() if l.startswith("const DATA = "))
    return json.loads(line[len("const DATA = "):])


def test_markdown_run_carries_the_text(tmp_path):
    doc = tmp_path / "letter.md"
    doc.write_text("1.\tWe act for Alder Ltd.\n2.\tSee paragraph 7 above.\n", encoding="utf-8")
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    js = (run / "workflow.js").read_text(encoding="utf-8")
    assert js.startswith("export const meta = {")
    assert prepare.PLACEHOLDER not in js
    data = _data(js)
    text = (run / "text.txt").read_text(encoding="utf-8")
    assert data["text"] == text and "pieces" not in data
    assert data["sha256"] == hashlib.sha256(text.encode("utf-8")).hexdigest()
    # The reader as validated, not the session's or the caller's
    assert (data["model"], data["effort"], data["variant"]) == ("opus", "high", "whole")
    assert "code" not in data   # the checks run in collect.py, not through the script
    meta = json.loads((run / "run.json").read_text(encoding="utf-8"))
    assert "text" not in meta and meta["words"] == len(text.split()) and meta["validated_up_to"] == prepare.LONGEST_VALIDATED


def test_the_script_is_ascii_and_carries_hidden_characters_exactly(tmp_path):
    doc = tmp_path / "hidden.txt"
    # curly apostrophe and quotes, en dash, soft hyphen, zero-width space, line separator, no-break space
    hidden = ("The Supplier" + chr(0x2019) + "s " + chr(0x201C) + "Goods" + chr(0x201D) + " " + chr(0x2013)
              + " inter" + chr(0x00AD) + "national" + chr(0x200B) + chr(0x2028) + "sale" + chr(0x00A0) + "terms.")
    doc.write_text(hidden, encoding="utf-8")
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    js = (run / "workflow.js").read_text(encoding="utf-8")
    assert js.isascii()
    assert _data(js)["text"] == hidden
    raw = (run / "workflow.js").read_bytes()
    assert not any(b < 32 and b != 10 for b in raw), "only line feeds: no CR, tab or other control byte"


def test_the_template_has_one_reader():
    js = (REF / "proofread.workflow.js").read_text(encoding="utf-8")
    assert js.isascii()
    assert js.count("agent(") == 1 and "echo" not in js and "pair" not in js


def test_word_document_keeps_numbers_tabs_and_spacing(tmp_path):
    docx = pytest.importorskip("docx")
    d = docx.Document()
    d.add_paragraph("1.1\tThe Supplier shall  deliver the goods , as agreed.")
    p = d.add_paragraph("1.2\tThe price is ")
    r = p.add_run("ten pounds")
    r.font.strike = True
    p.add_run("twenty pounds.")
    path = tmp_path / "agreement.docx"
    d.save(path)
    labels = []
    text = prepare.load_text(path, labels=labels)
    assert "1.1\tThe Supplier shall  deliver the goods , as agreed." in text
    assert "ten pounds" not in text and "twenty pounds." in text
    assert labels == []   # typed numbers are the paragraph's own text
    run = prepare.prepare(path, runs=tmp_path / "runs")
    assert json.loads((run / "run.json").read_text(encoding="utf-8"))["labels"] == []


def test_other_formats_are_refused(tmp_path):
    f = tmp_path / "a.rtf"
    f.write_text("x")
    with pytest.raises(SystemExit):
        prepare.load_text(f)


def _harness(tmp_path, sha, marks):
    out = tmp_path / "task.output"
    result = {"document": "note.md", "sha256": sha, "model": "opus", "effort": "medium", "marks": marks}
    out.write_text(json.dumps({"result": result, "totalTokens": 1060, "workflowProgress": []}), encoding="utf-8")
    return out, result


def test_collect_places_marks_runs_the_checks_and_counts_each_message_once(tmp_path):
    doc = tmp_path / "note.md"
    doc.write_text("1.\tThe Suplier shall deliver within ten (14) days.\n"
                   "3.\tThe Buyer\u2019s \u201cOrder\u201d shall state it.\n", encoding="utf-8")
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    text = (run / "text.txt").read_text(encoding="utf-8")
    sha = hashlib.sha256(text.encode("utf-8")).hexdigest()
    tdir = tmp_path / "wf"
    tdir.mkdir()
    usage = {"input_tokens": 10, "cache_creation_input_tokens": 1000, "cache_read_input_tokens": 0, "output_tokens": 50}
    lines = [json.dumps({"type": "assistant", "message": {"id": "m1", "usage": usage}})] * 3
    (tdir / "agent-a1.jsonl").write_text("\n".join(lines), encoding="utf-8")
    (tdir / "agent-a1.meta.json").write_text(json.dumps({"description": "read:1/1", "model": "opus"}))
    marks = [{"quote": "The Suplier shall", "fix": "The Supplier shall", "category": "typo"},
             {"quote": 'Buyer\'s "Order"', "fix": "Buyer's Order", "category": "punctuation"},
             {"quote": "not in the text", "fix": "", "category": "other"}]
    out, result = _harness(tmp_path, sha, marks)
    r = collect.collect(run, out, tdir)
    assert r["complete"] and r["coverage"] == {"answered": True, "unplaced": 1}
    placed = {f["quote"]: f for f in r["findings"]}
    assert text[placed["The Suplier shall"]["start"]:placed["The Suplier shall"]["end"]] == "The Suplier shall"
    assert "Order" in text[placed['Buyer\'s "Order"']["start"]:placed['Buyer\'s "Order"']["end"]]
    assert placed["not in the text"]["where"] == "unplaced"
    assert [f["note"] for f in r["code"]] == ["the words \"ten\" and the figure 14 differ",
                                              "3 follows 1 in the body; expected 1.1 or 2"]
    assert [f["repeats"] for f in r["code"]] == [False, False]
    assert "word" not in r   # a .md has no Word copy
    assert r["usage"]["total"] == 1060 and r["usage"]["readers"][0]["calls"] == 1
    md = (run / "findings.md").read_text(encoding="utf-8")
    assert "| line 1, cl. 1 | The Suplier shall | The Supplier shall |" in md
    assert "ambiguous" not in json.dumps(r) and "readers\": 1" not in json.dumps(r["coverage"])


def test_collect_flags_a_check_that_repeats_the_reader_once(tmp_path):
    doc = tmp_path / "note.md"
    doc.write_text("1.\tPayable within ten (14) days and six (6) weeks.\n", encoding="utf-8")
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    sha = hashlib.sha256((run / "text.txt").read_text(encoding="utf-8").encode("utf-8")).hexdigest()
    out, _ = _harness(tmp_path, sha, [{"quote": "ten (14) days", "fix": "", "category": "consistency",
                                       "note": "Words and figure differ."}])
    r = collect.collect(run, out)
    assert [(f["quote"], f["repeats"]) for f in r["code"]] == [("ten (14)", True)]
    md = (run / "findings.md").read_text(encoding="utf-8")
    assert "1 code check(s) repeat a mark" in md and "| code |" not in md


def test_collect_refuses_a_wrong_fingerprint_and_reports_an_unanswered_piece(tmp_path):
    doc = tmp_path / "note.md"
    doc.write_text("The Suplier shall deliver.\n", encoding="utf-8")
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    sha = hashlib.sha256((run / "text.txt").read_text(encoding="utf-8").encode("utf-8")).hexdigest()
    out, _ = _harness(tmp_path, sha, None)
    r = collect.collect(run, out)
    assert r["complete"] is False and "Read in full: **NO**" in (run / "findings.md").read_text(encoding="utf-8")
    out, _ = _harness(tmp_path, "0" * 64, [])
    with pytest.raises(SystemExit):
        collect.collect(run, out)


def test_a_document_longer_than_any_validated_is_read_whole_and_says_so(tmp_path, monkeypatch):
    # No split. One reader takes the whole text; the report says it is past the validated length.
    doc = tmp_path / "long.txt"
    doc.write_text("\n".join("This sentence has five words." * 20 for _ in range(150)), encoding="utf-8")
    monkeypatch.setattr(prepare, "LONGEST_VALIDATED", 1000)
    run = prepare.prepare(doc, runs=tmp_path / "runs")
    data = _data((run / "workflow.js").read_text(encoding="utf-8"))
    assert data["text"] == (run / "text.txt").read_text(encoding="utf-8") and "map" not in data
    sha = hashlib.sha256(data["text"].encode("utf-8")).hexdigest()
    out, _ = _harness(tmp_path, sha, [])
    collect.collect(run, out)
    assert "longer than the longest validated (1,000 words)" in (run / "findings.md").read_text(encoding="utf-8")


def test_install_puts_the_reader_and_the_skill_in_the_users_folders(tmp_path):
    assert (prepare.AGENTS_HOME / "legal-proofreader.md").is_file()
    skill = prepare.SKILLS_HOME / "proofread"
    assert (skill / "SKILL.md").is_file() and (skill / "scripts" / "prepare.py").is_file()
    assert (skill / "agents" / "legal-proofreader.md").is_file()
