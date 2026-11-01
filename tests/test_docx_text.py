"""docx_text.py: the operative text of a Word document, built here from minimal Word XML."""
import importlib.util
import sys
import zipfile
from pathlib import Path

_P = Path(__file__).resolve().parents[1] / "proofread" / "scripts" / "docx_text.py"
_spec = importlib.util.spec_from_file_location("test_docx_text_mod", _P)
dt = importlib.util.module_from_spec(_spec)
sys.modules["test_docx_text_mod"] = dt
_spec.loader.exec_module(dt)

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'


def docx(tmp_path, body, numbering=None, name="d.docx"):
    p = tmp_path / name
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
        z.writestr("word/document.xml", f"<w:document {W}><w:body>{body}</w:body></w:document>")
        if numbering:
            z.writestr("word/numbering.xml", f"<w:numbering {W}>{numbering}</w:numbering>")
    return p


def run(text, strike=False):
    rpr = "<w:rPr><w:strike/></w:rPr>" if strike else ""
    return f'<w:r>{rpr}<w:t xml:space="preserve">{text}</w:t></w:r>'


def test_tracked_changes_are_accepted_and_struck_text_is_out(tmp_path):
    body = ("<w:p>" + run("The ") + f'<w:del w:id="1" w:author="A"><w:r><w:delText>old</w:delText></w:r></w:del>'
            + f'<w:ins w:id="2" w:author="A">{run("new")}</w:ins>' + run(" price, ") + run("ten", strike=True)
            + run("twenty pounds.") + "</w:p>")
    assert dt.operative_text(docx(tmp_path, body)) == "The new price, twenty pounds."


def test_spacing_is_kept_as_written(tmp_path):
    body = "<w:p>" + run("The Supplier shall  deliver , as agreed.") + "</w:p>"
    assert dt.operative_text(docx(tmp_path, body)) == "The Supplier shall  deliver , as agreed."


def test_word_numbering_is_put_back_and_its_place_recorded(tmp_path):
    numbering = ('<w:abstractNum w:abstractNumId="0">'
                 '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl>'
                 '<w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="lowerLetter"/><w:lvlText w:val="(%2)"/></w:lvl>'
                 '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>')

    def para(text, lvl):
        return (f'<w:p><w:pPr><w:numPr><w:ilvl w:val="{lvl}"/><w:numId w:val="1"/></w:numPr></w:pPr>'
                f"{run(text)}</w:p>")
    body = para("Definitions", 0) + para("first", 1) + para("second", 1) + para("Payment", 0)
    labels = []
    text = dt.operative_text(docx(tmp_path, body, numbering), labels=labels)
    assert text.splitlines() == ["1. Definitions", "(a) first", "(b) second", "2. Payment"]
    assert [text[a:b] for a, b in labels] == ["1.", "(a)", "(b)", "2."]


def test_a_table_is_read_cell_by_cell(tmp_path):
    body = ("<w:tbl><w:tr><w:tc><w:p>" + run("Seller") + "</w:p></w:tc><w:tc><w:p>" + run("Shares")
            + "</w:p></w:tc></w:tr></w:tbl>")
    assert dt.operative_text(docx(tmp_path, body)) == "Seller\nShares"
