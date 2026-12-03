"""docx_text.py: the formatting a Word document's runs carry, read for the formatting check, and
where each run lands in the text. Both are asked for; a reading that does not ask is exactly as
before."""
import importlib.util
import sys
from pathlib import Path

import pytest

pytest.importorskip("docx")
from docx import Document  # noqa: E402
from docx.enum.text import WD_COLOR_INDEX  # noqa: E402
from docx.shared import Pt, RGBColor  # noqa: E402

_P = Path(__file__).resolve().parents[1] / "proofread" / "scripts" / "docx_text.py"
_spec = importlib.util.spec_from_file_location("test_docx_text_formatting_mod", _P)
dt = importlib.util.module_from_spec(_spec)
sys.modules["test_docx_text_formatting_mod"] = dt
_spec.loader.exec_module(dt)


def _doc(tmp_path):
    doc = Document()
    p = doc.add_paragraph()
    p.add_run("Plain, ")
    p.add_run("bold").bold = True
    p.add_run(" and ")
    r = p.add_run("struck")
    r.font.strike = True
    p.add_run(" then ")
    r = p.add_run("Arial 9 white")
    r.font.name, r.font.size, r.font.color.rgb = "Arial", Pt(9), RGBColor(0xFF, 0xFF, 0xFF)
    q = doc.add_paragraph(style="Heading 1")
    q.add_run("A heading").font.highlight_color = WD_COLOR_INDEX.YELLOW
    t = doc.add_table(rows=1, cols=1)
    t.rows[0].cells[0].paragraphs[0].add_run("In a cell")
    path = tmp_path / "f.docx"
    doc.save(path)
    return path


def test_a_reading_that_does_not_ask_carries_no_formatting(tmp_path):
    paras = dt.paragraphs(_doc(tmp_path))
    assert all("para" not in p and all("fmt" not in s for s in p["segs"]) for p in paras)
    labels_a, labels_b = [], []
    assert dt.operative_text(_doc(tmp_path), labels_a) == \
        dt.text_from(dt.paragraphs(_doc(tmp_path), formatting=True), labels_b)
    assert labels_a == labels_b


def test_each_run_carries_its_formatting_and_each_paragraph_its_record(tmp_path):
    paras = dt.paragraphs(_doc(tmp_path), formatting=True)
    first = {s["text"]: s["fmt"] for s in paras[0]["segs"]}
    assert first["bold"]["props"]["b"] and not first["Plain, "]["props"].get("b")
    white = first["Arial 9 white"]
    assert white["props"]["font"] == "Arial" and white["props"]["sz"] == 18
    assert white["props"]["color"] == (255, 255, 255) and {"font", "sz", "color"} <= set(white["direct"])
    assert white["style"]["font"] != "Arial"
    head, cell = paras[1], paras[2]
    assert head["para"]["heading"] == "name" and head["segs"][0]["fmt"]["props"]["highlight"] == "yellow"
    assert cell["para"]["in_table"] and not paras[0]["para"]["in_table"]
    assert paras[0]["para"]["default_style"]


def test_spans_place_each_run_in_the_text(tmp_path):
    paras = dt.paragraphs(_doc(tmp_path), formatting=True)
    spans = []
    text = dt.text_from(paras, spans=spans)
    assert len(spans) == len(paras)
    for p, sp in zip(paras, spans):
        start, at = sp
        for s, a in zip(p["segs"], at):
            if s["struck"]:
                assert a is None
            else:
                assert text[a:a + len(s["text"])] == s["text"]
    assert "struck" not in text
