"""Mark a proofread in a copy of the Word document (Windows and Microsoft Word only).

    python word_marks.py "<run dir>"

collect.py calls this for a Word document; it can also be run again on a collected run. It reads
the run (`run.json`, `text.txt`, `result.json`) and writes `<document> - proofread.docx` beside
it: each fix as a tracked change, and each note, each mark the reader could not correct, and each
code check as a comment (a mark on hidden or struck words, which Word's Find cannot see, is
commented on the visible words beside them). What it placed, or why it made no copy, goes into `result.json` and
`findings.md` through collect.py's one writer. Word is driven through `word_session.py`: a
dedicated process, copies only, the user's own Word never touched. The original document is never
written to.

The fixes are made untracked in one copy, and Word's own comparison of that copy against the
original produces the tracked changes, attributed to "Proofread". So the marks never carry the
user's name, and Word's user name is never changed.

A mark is found by its words and by which occurrence of them it is, counted in Word's own text:
the run's text less each clause number Word generates (prepare.py records where they sit). A mark
whose words Word does not hold exactly as often as that text does is listed, never placed by
guesswork.
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Dict, Iterator, List, Optional, Sequence, Tuple

HERE = Path(__file__).resolve().parent
AUTHOR = "Proofread"
INITIALS = "PR"
FIND_MAX = 250            # Word's Find takes at most 255 characters

# Word constants
WD_FORMAT_DOCX = 16
WD_FIND_STOP = 0
WD_COLLAPSE_END = 0
WD_DO_NOT_SAVE = 0

# Word's comparison for the copy: word_session's defaults, and also whitespace (a doubled space
# is an error the reader fixes), comments (the copy's own comments are kept), headers and fields;
# no moves (a proofread moves nothing).
COMPARE = dict(CompareWhitespace=True, CompareHeaders=True, CompareFields=True, CompareComments=True,
               CompareMoves=False)

_mods: Dict[str, object] = {}


def _load(name: str, path: Path):
    if name not in _mods:
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _mods[name] = mod
    return _mods[name]


def word_automation():
    return _load("proofread_word_session", HERE / "word_session.py")


def collect_mod():
    return _load("proofread_collect", HERE / "collect.py")


# ---------------------------------------------------------------------------
# Planning: pure, tested without Word
# ---------------------------------------------------------------------------

def _same(a: str, b: str) -> bool:
    """Two characters the edit treats as the same: equal once quote and dash glyphs are unified,
    or both whitespace. The reader sees a tab as a space (the JSON fix), so its fix says "9.4
    Where" for the text's "9.5<tab>Where"; the tab is the document's and is never an edit."""
    if a.isspace() and b.isspace():
        return True
    g = collect_mod().GLYPHS
    return a.translate(g) == b.translate(g)


def edit_region(was: str, fix: str) -> Tuple[int, int, str]:
    """The smallest stretch of `was` to replace, widened to whole words, and what replaces it:
    (start, end, new) with was[start:end] -> new. "form the" -> "from the" changes "form"."""
    p = 0
    while p < len(was) and p < len(fix) and _same(was[p], fix[p]):
        p += 1
    if p == len(was) == len(fix):
        return p, p, ""   # the same but for whitespace or quote glyphs: nothing to change
    s = 0
    while s < len(was) - p and s < len(fix) - p and _same(was[-1 - s], fix[-1 - s]):
        s += 1
    a, b = p, len(was) - s
    fb = len(fix) - s
    # Widen to whole words where the cut falls inside one, keeping the two strings in step
    # (the stretches outside [a, b) are the same in both).
    while a > 0 and not was[a - 1].isspace():
        a -= 1
    while 0 < b < len(was) and not was[b - 1].isspace() and not was[b].isspace() and fb < len(fix):
        b += 1
        fb += 1
    return a, b, fix[a:fb]


def _align(quote: str, was: str) -> Optional[Tuple[List[int], List[bool]]]:
    """For each index of the reader's quote (and its end), the index of the same place in the
    text's words (`was`, where collect.py placed the quote), and whether it sits in a run of
    whitespace whose length the quote does not share. None if the two do not line up, which
    collect.py's matching should never allow."""
    g = collect_mod().GLYPHS
    at = [0] * (len(quote) + 1)
    loose = [False] * len(quote)
    i = j = 0
    while i < len(quote):
        if quote[i].isspace():
            i2, j2 = i, j
            while i2 < len(quote) and quote[i2].isspace():
                i2 += 1
            while j2 < len(was) and was[j2].isspace():
                j2 += 1
            same = i2 - i == j2 - j
            for k in range(i, i2):
                at[k] = j + (k - i) if same else j
                loose[k] = not same
            i, j = i2, j2
            continue
        if j >= len(was) or quote[i].translate(g) != was[j].translate(g):
            return None
        at[i] = j
        i += 1
        j += 1
    at[len(quote)] = j
    return at, loose


def text_edit(quote: str, fix: str, was: str) -> Tuple[int, int, str]:
    """The edit as `edit_region` gives it, in the text's own words. It is worked out between the
    reader's quote and its fix, which share the reader's spacing, and then carried onto the text:
    a reader that sets out a table with spaces the document does not have fixes one cell, not
    three. Spacing the reader added is never an edit."""
    quote, fix = quote.strip(), fix.strip()
    aligned = _align(quote, was) if quote else None
    if aligned is None:
        return edit_region(was, fix)
    at, loose = aligned
    a, b, new = edit_region(quote, fix)
    if a < b and not new.strip() and all(loose[a:b]):
        return at[a], at[a], ""
    return at[a], at[b], new


def find_text(s: str) -> str:
    """A literal for Word's Find: caret doubled, tab and paragraph mark as Word's codes."""
    return s.replace("^", "^^").replace("\t", "^t").replace("\r\n", "\n").replace("\n", "^p")


def find_cost(s: str) -> int:
    """The length of `s` as Word's Find counts it: a caret, tab or paragraph mark is two."""
    return len(s) + sum(s.count(c) for c in "^\t\n")


def search_window(was: str, a: int, b: int) -> Tuple[int, int]:
    """The part of `was` to search for: all of it, or (when too long for Find) the stretch
    [a, b) with as much context either side as fits."""
    if find_cost(was) <= FIND_MAX:
        return 0, len(was)
    x, y = a, b
    grew = True
    while grew:
        grew = False
        if x > 0 and find_cost(was[x - 1:y]) <= FIND_MAX:
            x -= 1
            grew = True
        if y < len(was) and find_cost(was[x:y + 1]) <= FIND_MAX:
            y += 1
            grew = True
    return x, y


def word_view(text: str, labels: Sequence[Sequence[int]]) -> Tuple[str, List[int], bytearray]:
    """Word's own text, as far as the run's text can say: the text less each clause number Word
    generates and the space docx_text.py puts after it. Returns the view, the view index of
    each index of the text (and of its end), and which characters of the text are not in Word's."""
    gone = bytearray(len(text))
    for a, b in labels:
        if b < len(text) and text[b] == " ":
            b += 1
        gone[a:b] = b"\x01" * (b - a)
    at: List[int] = []
    out: List[str] = []
    for i, c in enumerate(text):
        at.append(len(out))
        if not gone[i]:
            out.append(c)
    at.append(len(out))
    return "".join(out), at, gone


def _line(s: str, a: int, b: int) -> Tuple[int, int]:
    """The line of `s` holding [a, b), or all of `s` when [a, b) crosses a line end. Word's Find
    does not cross from one table cell to the next, and the run's text ends a cell with a line."""
    if "\n" in s[a:b]:
        return 0, len(s)
    lo = s.rfind("\n", 0, a) + 1
    hi = s.find("\n", b)
    return lo, len(s) if hi < 0 else hi


def plan(text: str, findings: List[Dict], code: List[Dict], labels: Sequence[Sequence[int]] = ()) -> List[Dict]:
    """One operation per mark: a tracked change ("edit"), a comment, or both, each tied to the
    exact words of Word's text it sits on, which occurrence of them it is, and how often they
    occur. A code check collect.py flagged as repeating a reader's mark is left out."""
    view, at, gone = word_view(text, labels)
    ops: List[Dict] = []
    for f in findings + [c for c in code if not c.get("repeats")]:
        if f.get("start") is None:
            ops.append({"kind": "skip", "why": "unplaced", "mark": f})
            continue
        # A mark on words Word's Find cannot see (hidden text), or that are not in the text at all
        # (struck text), carries an anchor: the nearest words Word shows, where its comment goes.
        anchored = bool(f.get("anchor"))
        s, e = f["anchor"] if anchored else (f["start"], f["end"])
        was = text[s:e]
        fix = f.get("fix") or ""
        note = (f.get("note") or "").strip()
        is_code = f.get("source") == "code"
        edit, comment, no_change = None, None, False
        if not is_code and fix and not fix.startswith("?"):
            a, b, new = text_edit(f.get("quote") or "", fix, was)
            if a != b or new:
                edit = (a, b, new)
            else:
                no_change = True   # the same words but for spacing or quote glyphs
        if edit and any(gone[s + edit[0]:s + max(edit[1], edit[0] + 1)]):
            # A fix to a clause number Word generates: Word's numbering is changed in Word, not
            # typed over, so it is said in a comment on the paragraph.
            comment = f"Numbering: should read {edit[2].strip()}. {note}".strip()
            edit = None
        elif is_code:
            comment = f"Check: {note}"
        elif edit is None:
            if no_change and not note:
                continue
            comment = (" ".join(x for x in (note, "" if no_change else f"Should read: {fix}" if fix else "") if x)
                       or "Check this.")
        elif note:
            comment = note
        # Into Word's text: the mark's words on the line the edit is on, or on the first line of
        # the mark with words in it. A comment on a few characters (a bare clause number, or one
        # Word generates and so is not in its text at all) sits on the rest of its line, which
        # Word can find by its words.
        vs, ve = at[s], at[e]
        vwas = view[vs:ve]
        if edit:
            va, vb = at[s + edit[0]] - vs, at[s + edit[1]] - vs
            lo, hi = _line(vwas, va, vb)
            base, end = vs + lo, vs + hi
        else:
            lo = len(vwas) - len(vwas.lstrip()) if vwas.strip() else 0
            lo, hi = _line(vwas, lo, lo)
            base, end = vs + lo, vs + hi
            if end - base < 20 and not anchored:
                nl = view.find("\n", base)
                end = len(view) if nl < 0 else nl
        seg = view[base:end]
        # An edit is searched for with what fits round it; a comment sits on its words' start.
        ea, eb = (va - lo, vb - lo) if edit else (0, 0)
        x, y = search_window(seg, ea, eb)
        search = seg[x:y]
        if not search.strip():
            ops.append({"kind": "skip", "why": "no words of its own in Word's text", "mark": f})
            continue
        if find_cost(search) > FIND_MAX:
            ops.append({"kind": "skip", "why": "the edit is too long for Word's Find", "mark": f})
            continue
        ops.append({"kind": "edit" if edit else "comment", "start": s, "mark": f, "search": search,
                    "nth": view.count(search, 0, base + x), "total": view.count(search),
                    "edit": (ea - x, eb - x, edit[2]) if edit else None, "comment": comment,
                    # the same edit in the run's text, by which the copy is checked
                    "text_edit": (s + edit[0], s + edit[1], edit[2]) if edit else None})
    # From the end of the document back: an edit then never moves anything still to be found.
    # At the same place, comments go before edits, while their words are still there.
    return sorted(ops, key=lambda o: (o.get("start", -1), o["kind"] == "comment"), reverse=True)


def has_tracked_changes(docx: Path) -> bool:
    """Whether the document body carries revisions not yet accepted or rejected."""
    import zipfile
    with zipfile.ZipFile(docx) as z:
        body = z.read("word/document.xml").decode("utf-8", "replace")
    return bool(re.search(r"<w:(ins|del|moveFrom|moveTo)\b", body))


# ---------------------------------------------------------------------------
# Word
# ---------------------------------------------------------------------------

def _occurrences(doc, search: str) -> Iterator:
    """Each occurrence of `search` in the main text, in order."""
    rng = doc.Content
    f = rng.Find
    f.ClearFormatting()
    while f.Execute(FindText=find_text(search), MatchCase=True, MatchWholeWord=False, MatchWildcards=False,
                    MatchSoundsLike=False, MatchAllWordForms=False, Forward=True, Wrap=WD_FIND_STOP, Format=False):
        yield doc.Range(rng.Start, rng.End)
        rng.Collapse(WD_COLLAPSE_END)


def _comment(doc, rng, text: str) -> None:
    c = doc.Comments.Add(rng, text)
    try:
        c.Author = AUTHOR
        c.Initial = INITIALS
    except Exception:                                          # noqa: BLE001
        c.Range.Text = f"{AUTHOR}: {text}"


def apply(doc, ops: List[Dict]) -> Dict[str, list]:
    """Make each operation in `doc`, an untouched copy. Every mark is found first, while the copy
    is untouched, and only where Word holds its words exactly as often as the run's text does.
    Word's ranges are live, so each keeps its place while the changes are then made from the end
    back, even one that overlaps another mark's words."""
    done: Dict[str, list] = {"changed": [], "commented": [], "not_found": [], "skipped": []}
    found = []
    for op in ops:
        if op["kind"] == "skip":
            done["skipped"].append({**op["mark"], "why": op["why"]})
            continue
        try:
            hits = list(_occurrences(doc, op["search"]))
            if len(hits) != op["total"]:
                done["not_found"].append({**op["mark"], "why": f"Word holds these words {len(hits)} time(s), "
                                                               f"the text {op['total']}"})
                continue
            rng = hits[op["nth"]]
            target = doc.Range(rng.Start + op["edit"][0], rng.Start + op["edit"][1]) if op["edit"] else None
            found.append((op, rng, target))
        except Exception as ex:                                # noqa: BLE001
            done["not_found"].append({**op["mark"], "why": f"Word refused it: {ex}"[:300]})
    for op, rng, target in found:
        try:
            if op["comment"]:
                _comment(doc, rng, op["comment"])
            if target is not None:
                target.Text = op["edit"][2].replace("\r\n", "\n").replace("\n", "\r")
                done["changed"].append(op["mark"])
            else:
                done["commented"].append(op["mark"])
        except Exception as ex:                                # noqa: BLE001
            # One mark Word refuses is listed; the rest of the copy is still made.
            done["not_found"].append({**op["mark"], "why": f"Word refused it: {ex}"[:300]})
    return done


def _carry_properties(original, compared) -> None:
    """Word's comparison builds a new document. The original's custom document properties are
    carried onto it. Through Word's late binding the collection is iterated (Item(i) is "Member
    not found") and Add takes its arguments by position (it refuses keywords)."""
    have = {p.Name for p in compared.CustomDocumentProperties}
    for p in original.CustomDocumentProperties:
        if p.Name not in have:
            compared.CustomDocumentProperties.Add(p.Name, False, p.Type, p.Value)


def mark_document(run_dir: Path) -> Dict:
    run = json.loads((run_dir / "run.json").read_text(encoding="utf-8"))
    res = json.loads((run_dir / "result.json").read_text(encoding="utf-8"))
    text = (run_dir / "text.txt").read_text(encoding="utf-8")
    src = Path(run["source"])
    if src.suffix.lower() != ".docx":
        raise SystemExit(f"word_marks: {src.name} is not a Word document; findings.md is the result")
    if has_tracked_changes(src):
        # Word's comparison would accept them silently in the copy. The proofread was of the
        # text as it would stand with them accepted; the author decides them first.
        raise SystemExit(f"word_marks: {src.name} has tracked changes not yet accepted or rejected. "
                         "Decide them in Word and proofread again; findings.md lists the marks meanwhile.")
    ops = plan(text, res["findings"], res["code"], run.get("labels", []))
    out = run_dir / f"{src.stem} - proofread.docx"
    wa = word_automation()
    report: Dict[str, list] = {}

    def work(app):
        tmp = Path(tempfile.mkdtemp(prefix="proofread-word-"))
        try:
            with wa.opened_copy(app, src, read_only=True) as original,                  wa.opened_copy(app, src, read_only=False) as revised:
                revised.TrackRevisions = False
                report.clear()
                report.update(apply(revised, ops))
                compared = wa.compare(app, original, revised, AUTHOR, **COMPARE)
                try:
                    if report["changed"] and compared.Revisions.Count == 0:
                        raise RuntimeError("Word's comparison produced no tracked changes")
                    _carry_properties(original, compared)
                    work_out = tmp / out.name
                    compared.SaveAs2(str(work_out), WD_FORMAT_DOCX)
                finally:
                    compared.Close(WD_DO_NOT_SAVE)
            shutil.copyfile(work_out, out)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    wa.with_word(work, fatal=(ImportError, SystemExit))
    return {"file": str(out), **{k: len(v) for k, v in report.items()},
            "not_found_marks": [{k: m.get(k) for k in ("where", "quote", "fix", "note", "source", "why")}
                                for m in report.get("not_found", []) + report.get("skipped", [])]}


def make(run_dir: Path) -> Dict:
    """Make the Word copy and record what it placed, or why it was not made, in the run's
    result.json and findings.md. A failure is recorded, not raised: the findings stand alone."""
    try:
        word = mark_document(run_dir)
    except (SystemExit, Exception) as ex:                      # noqa: BLE001
        word = {"error": str(ex) or type(ex).__name__}
    res = json.loads((run_dir / "result.json").read_text(encoding="utf-8"))
    res["word"] = word
    collect_mod().save(run_dir, res)
    return word


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Mark a proofread in a copy of the Word document.")
    ap.add_argument("run_dir")
    a = ap.parse_args(argv)
    s = make(Path(a.run_dir))
    if "error" in s:
        print(f"NO WORD COPY {s['error']}")
        return 1
    print(f"WORD      {s['file']}")
    print(f"MARKED    {s['changed']} tracked change(s), {s['commented']} comment(s)")
    if s["not_found"] or s["skipped"]:
        print(f"NOT MARKED {s['not_found'] + s['skipped']}: flagged in findings.md")
    return 0


if __name__ == "__main__":
    sys.exit(main())
