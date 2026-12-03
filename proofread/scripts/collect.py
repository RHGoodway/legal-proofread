"""Collect a proofreading run from what the Workflow harness wrote.

    python collect.py "<run dir>" --output "<task output file>" [--transcript "<workflow transcript dir>"]

Reads the reader's marks from the output file the harness writes when the workflow ends (not
from anything a session saves), checks they were made on this run's text, places each mark in
the text, runs the deterministic checks (for a Word document, the formatting check too, whose
hidden-text marks are reported first), adds each reader's tokens from the transcript, and
writes `result.json` and `findings.md` beside the run. For a Word document it then makes a copy
with tracked changes (`word_marks.py`, Windows and Word only); a failure there is reported, not
raised. `locate` is the one way a quoted span is found in the text; the bench scores with it too.
"""
from __future__ import annotations

import argparse
import hashlib
import importlib.util
import json
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple

HERE = Path(__file__).resolve().parent

# Glyphs a reader may type differently from the text: curly and straight quotes, dashes and the
# minus sign, and the spaces that are not plain spaces.
GLYPHS = str.maketrans({
    "\u2018": "'", "\u2019": "'", "\u201a": "'", "\u201b": "'", "\u201c": '"', "\u201d": '"',
    "\u201e": '"', "\u2013": "-", "\u2014": "-", "\u2212": "-", "\u00a0": " ", "\u2028": " ", "\u2029": " ",
})


_mods: Dict[str, object] = {}


def _load(name: str, path: Path):
    """Load a module by path once (a re-executed module breaks exception identity)."""
    if name not in _mods:
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _mods[name] = mod
    return _mods[name]


def _checks():
    return _load("proofread_checks", HERE / "checks.py")


def _format_checks():
    return _load("proofread_format_checks", HERE / "format_checks.py")


def formatting(run: Dict, text: str) -> Optional[Dict]:
    """The formatting check on the Word document read, or None for any other document. The
    reader cannot see formatting, so these marks are never treated as repeating its own."""
    src = Path(str(run.get("source", "")))
    if src.suffix.lower() != ".docx":
        return None
    if not src.is_file():
        return {"checked": False, "why": "the Word file is no longer where it was read", "marks": []}
    return _format_checks().run(src, text)


def _norm(s: str) -> Tuple[str, List[int]]:
    """The text with whitespace runs collapsed and glyphs unified, and for each character of it
    the index of the character it came from."""
    t: List[str] = []
    m: List[int] = []
    space = False
    for i, c in enumerate(s.translate(GLYPHS)):
        if c.isspace():
            if not space and t:
                t.append(" ")
                m.append(i)
            space = True
            continue
        space = False
        t.append(c)
        m.append(i)
    if t and t[-1] == " ":
        t.pop()
        m.pop()
    return "".join(t), m


def locate(text: str, quote: str) -> Optional[Tuple[int, int]]:
    """Where a quoted span first sits in the text, as (start, end), or None when the words are
    not there. Never a guess: an unplaced mark is reported as unplaced."""
    hay, m = _norm(text)
    q, _ = _norm(quote.strip())
    i = hay.find(q) if q else -1
    if i < 0:
        return None
    return m[i], m[i + len(q) - 1] + 1


def usage_from_transcripts(transcript_dir: Path) -> List[Dict]:
    """Per reader: fresh input, cache writes, cache reads and output, each API message counted
    once (the transcript repeats a message's usage on every content block)."""
    readers = []
    for f in sorted(transcript_dir.glob("agent-*.jsonl")):
        meta = {}
        mf = transcript_dir / (f.stem + ".meta.json")
        if mf.is_file():
            meta = json.loads(mf.read_text(encoding="utf-8"))
        by_msg: Dict[str, Dict] = {}
        for line in f.read_text(encoding="utf-8").splitlines():
            try:
                o = json.loads(line)
            except ValueError:
                continue
            msg = o.get("message") or {}
            u = msg.get("usage")
            if o.get("type") == "assistant" and u:
                by_msg[msg.get("id") or str(len(by_msg))] = u
        tot = {"input": 0, "cache_write": 0, "cache_read": 0, "output": 0}
        for u in by_msg.values():
            tot["input"] += u.get("input_tokens", 0) or 0
            tot["cache_write"] += u.get("cache_creation_input_tokens", 0) or 0
            tot["cache_read"] += u.get("cache_read_input_tokens", 0) or 0
            tot["output"] += u.get("output_tokens", 0) or 0
        tot["total"] = sum(tot.values())
        readers.append({"agent": f.stem, "label": meta.get("description"), "model": meta.get("model"),
                        "agent_type": meta.get("agentType"), "calls": len(by_msg), **tot})
    return readers


def collect(run_dir: Path, output: Path, transcript: Optional[Path] = None, word: bool = True) -> Dict:
    run = json.loads((run_dir / "run.json").read_text(encoding="utf-8"))
    text = (run_dir / "text.txt").read_text(encoding="utf-8")
    raw = output.read_text(encoding="utf-8").strip() if output.is_file() else ""
    if not raw:
        raise SystemExit(f"collect: {output} is empty: the workflow has not finished")
    out = json.loads(raw)
    res = out.get("result")
    if not isinstance(res, dict) or "marks" not in res:
        raise SystemExit(f"collect: {output} holds no proofreading result")
    sha = hashlib.sha256(text.encode("utf-8")).hexdigest()
    if not (res.get("sha256") == run["sha256"] == sha):
        raise SystemExit("collect: the result was not run on this run's text (fingerprints differ)")

    c = _checks()
    st = c.parse_structure(text)   # once per run: every mark's place is read from it

    def where(start: Optional[int]) -> str:
        if start is None:
            return "unplaced"
        line = text.count("\n", 0, start)
        ctx, num = st["line_ctx"][line] if line < len(st["line_ctx"]) else ("body", None)
        label = f"line {line + 1}"
        if num is not None:
            label += f", {'cl.' if ctx == 'body' else ctx + ' para'} {'.'.join(map(str, num))}"
        return label

    findings: List[Dict] = []
    for m in res["marks"] or []:
        span = locate(text, m.get("quote", ""))
        findings.append({"source": "reader", "category": m.get("category", ""), "quote": m.get("quote", ""),
                         "fix": m.get("fix", ""), "note": m.get("note", ""),
                         "start": span[0] if span else None, "end": span[1] if span else None})
    code = [{k: f[k] for k in ("source", "category", "quote", "fix", "note", "start", "end")} for f in c.run(text)]
    fmt = formatting(run, text)
    if fmt is not None:
        code += fmt.pop("marks")
    # A code check on words the reader has already marked only repeats it. It is kept (the bench
    # scores the checks on their own) but flagged here, once, for the report and the Word copy.
    # A formatting mark never repeats one: the reader cannot see formatting.
    placed = [(f["start"], f["end"]) for f in findings if f["start"] is not None]
    for f in code:
        f["repeats"] = f["category"] not in _format_checks().CATEGORIES and \
            any(f["start"] < e and s < f["end"] for s, e in placed)
    code.sort(key=lambda f: (f["start"], f["end"]))
    for f in findings + code:
        f["where"] = where(f["start"])
    findings.sort(key=lambda f: (f["start"] is None, f["start"] or 0))

    coverage = {"answered": res["marks"] is not None, "unplaced": sum(1 for f in findings if f["start"] is None)}
    readers = usage_from_transcripts(transcript) if transcript else []
    usage = {"harness_total": out.get("totalTokens"),
             "readers": readers or [{"label": a.get("label"), "tokens": a.get("tokens")}
                                    for a in out.get("workflowProgress", []) if a.get("type") == "workflow_agent"]}
    if readers:
        for k in ("input", "cache_write", "cache_read", "output", "total"):
            usage[k] = sum(r[k] for r in readers)
    result = {"run": run_dir.name, "document": run["document"], "variant": run.get("variant", "whole"),
              "model": res.get("model"), "effort": res.get("effort"), "words": run.get("words"),
              "validated_up_to": run.get("validated_up_to"), "complete": coverage["answered"],
              "coverage": coverage, "usage": usage, "findings": findings, "code": code}
    if fmt is not None:
        result["formatting"] = fmt
    save(run_dir, result)
    if word and str(run.get("source", "")).lower().endswith(".docx"):
        # The Word copy is made from what was just saved, and records itself, or its failure, there.
        result["word"] = _load("proofread_word_marks", HERE / "word_marks.py").make(run_dir)
    return result


def hidden_marks(r: Dict) -> List[Dict]:
    return [f for f in r.get("code", []) if f["category"] == "hidden text"]


def report_hidden(r: Dict) -> None:
    """Hidden text goes first in what the session tells the user."""
    hidden = hidden_marks(r)
    if hidden:
        print(f"HIDDEN    {len(hidden)} place(s) of hidden text in the document (say this first):")
        for f in hidden:
            print(f"  {f['where']} | {f['note']}")


def save(run_dir: Path, result: Dict) -> None:
    """The one writer of a run's result.json and findings.md: collect.py, then the Word copy."""
    (run_dir / "result.json").write_text(json.dumps(result, indent=1, ensure_ascii=False), encoding="utf-8")
    (run_dir / "findings.md").write_text(render(result), encoding="utf-8")


def render(r: Dict) -> str:
    cov = r["coverage"]
    lines = [f"# Proofread: {r['document']}", "",
             f"Model {r['model']}, effort {r['effort']}; {r['words']} words.",
             f"Read in full: **{'yes' if r['complete'] else 'NO'}** (the reader "
             f"{'answered' if cov['answered'] else 'did not answer'}).", ""]
    hidden = hidden_marks(r)
    if hidden:
        lines += [f"**HIDDEN TEXT: {len(hidden)} place(s).** The Word document holds words its reader does not "
                  "see (set as hidden, coloured like the page, or too small to read), and the proofread read them "
                  "as ordinary text. Hidden text in a counterparty's draft is where an instruction aimed at an AI "
                  "would be put. Each place is marked *hidden text* below; read it before relying on the "
                  "document.", ""]
    fmt = r.get("formatting")
    if fmt and not fmt.get("checked"):
        lines.append(f"The formatting was not checked: {fmt.get('why')}.")
    longest = r.get("validated_up_to")
    if longest and (r.get("words") or 0) > longest:
        lines.append(f"The document is longer than the longest validated ({longest:,} words). It was read whole, "
                     "by one reader, as every document is.")
    if cov["unplaced"]:
        lines.append(f"{cov['unplaced']} mark(s) quote words that are not in the text: listed as unplaced.")
    repeats = sum(1 for f in r["code"] if f.get("repeats"))
    if repeats:
        lines.append(f"{repeats} code check(s) repeat a mark of the reader's and are not listed again.")
    w = r.get("word")
    if w:
        if "error" in w:
            lines.append(f"The Word copy was not made: {w['error']}")
        else:
            missed = w.get("not_found", 0) + w.get("skipped", 0)
            lines.append(f"Word copy: {Path(w['file']).name}, with {w.get('changed', 0)} tracked change(s) and "
                         f"{w.get('commented', 0)} comment(s)"
                         + (f"; {missed} mark(s) not placed in it, marked *not in the Word copy* below." if missed
                            else "; every mark placed."))
    lines += ["", "| Where | As written | Should read | Note | From |", "| --- | --- | --- | --- | --- |"]

    def cell(s):
        return (s or "").replace("|", "\\|").replace("\n", " ")
    absent = {(m.get("where"), m.get("quote")) for m in (w or {}).get("not_found_marks", [])}
    for f in sorted(r["findings"] + [c for c in r["code"] if not c.get("repeats")],
                    key=lambda f: (f["start"] is None, f["start"] or 0)):
        flag = " *not in the Word copy*" if (f["where"], f["quote"]) in absent else ""
        lines.append(f"| {cell(f['where'])}{flag} | {cell(f['quote'])} | {cell(f['fix'])} | {cell(f.get('note'))} | "
                     f"{cell(f['source'])} |")
    u = r["usage"]
    if "total" in u:
        lines += ["", f"Tokens: {u['total']:,} (fresh input {u['input']:,}, cache write {u['cache_write']:,}, "
                      f"cache read {u['cache_read']:,}, output {u['output']:,})."]
    return "\n".join(lines) + "\n"


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Collect a proofreading run.")
    ap.add_argument("run_dir")
    ap.add_argument("--output", required=True, help="the output file the Workflow notification names")
    ap.add_argument("--transcript", help="the workflow's transcript dir, for each reader's tokens")
    ap.add_argument("--no-word", action="store_true", help="do not make the Word copy")
    a = ap.parse_args(argv)
    r = collect(Path(a.run_dir), Path(a.output), Path(a.transcript) if a.transcript else None, not a.no_word)
    u = r["usage"]
    report_hidden(r)
    print(f"COMPLETE  {'yes' if r['complete'] else 'NO'}")
    print(f"MARKS     {len(r['findings'])} from the reader, "
          f"{sum(1 for c in r['code'] if not c.get('repeats'))} more from the checks")
    if "total" in u:
        print(f"TOKENS    {u['total']:,} (output {u['output']:,})")
    print(f"REPORT    {Path(a.run_dir) / 'findings.md'}")
    w = r.get("word")
    if w:
        print(f"WORD      {w['error'] if 'error' in w else w['file']}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
