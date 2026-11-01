"""Score proofreading runs against a planted-error key.

    python score.py --key "<doc>.key.json" --run "<run dir>" [--run ...]
    python score.py --table "<runs dir>" --keys "<folder of keys>"      # every collected run, one table

A planted error is caught when a mark's place in the text overlaps the planted words. For a
numbering, cross-reference, consistency or definition error, two more rules apply, in this
order, each to a planted error not yet caught and a mark not yet counted:
- a mark of one of those kinds whose note names the planted error's clause or paragraph (and its
  schedule, if it is in one): the reader marked the other half of the pair and said where the
  planted half is;
- a mark on the same line: the reader pointed at the clause number or the line.
Each mark counts once. Marks that match no planted error are listed as extras to look at: some
will be real errors in the base text, which a clean copy of the document can settle.

The key gives one half of a pair as the planted error, and a reader may fairly fix the other
way (a cap stated in two figures, where the text never says which is right). The naming rule
credits a mark on either half; whether the fix goes the key's way is not scored.

Keep a key away from the skill: nothing in the skill reads it, and the skill must never be tuned
from it, or the score measures the tuning rather than the proofreading.

A key is a JSON object with `document` (the document's file name) and an `errors` list; each
error has `id`, `category` (one of the reader's categories), `as_written` (the planted words,
exactly as they appear in the document), `correct`, `paragraph` and `position` (early, middle or
late).
"""
from __future__ import annotations

import argparse
import importlib.util
import json
import re
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple

LOOSE = {"numbering", "cross-reference", "consistency", "definition"}

# API list prices, dollars per million tokens: fresh input, cache write, cache read, output
# (as at September 2026; cache write at 1.25x input; check the current prices). A run's cost
# is priced from each reader's own token breakdown; "session" runs are priced as Opus.
PRICES = {"opus": (4.0, 5.0, 0.20, 20.0), "sonnet": (2.0, 2.5, 0.20, 10.0), "haiku": (1.0, 1.25, 0.10, 5.0)}


def cost(usage: Dict, model: str) -> Optional[float]:
    readers = [r for r in usage.get("readers", []) if "input" in r]
    if not readers:
        return None
    total = 0.0
    for r in readers:
        p = PRICES.get(r.get("model") or model, PRICES["opus"])
        total += (r["input"] * p[0] + r["cache_write"] * p[1] + r["cache_read"] * p[2] + r["output"] * p[3]) / 1e6
    return total


def _collect():
    """collect.py's locate is the one way a quoted span is found in the text; the bench scores
    with the same rule the skill places marks with."""
    if "mod" not in _collect.__dict__:
        spec = importlib.util.spec_from_file_location(
            "proofread_collect", Path(__file__).resolve().parents[1] / "scripts" / "collect.py")
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _collect.mod = mod
    return _collect.mod


def locate(text: str, quote: str) -> Optional[Tuple[int, int]]:
    return _collect().locate(text, quote)


def line_of(text: str, pos: int) -> int:
    return text.count("\n", 0, pos)


def names(note: str, ctx: str, num: Optional[Tuple[int, ...]]) -> bool:
    """Whether a mark's note names this place: "clause 20.5", "para 56", or, in a schedule,
    "Schedule 6 para 4.1" in any order."""
    if not num or not note:
        return False
    n = re.escape(".".join(map(str, num)))
    if not re.search(rf"\b(?:clause|paragraph|para|cl)s?\.?\s+{n}(?!\.?\d)", note, re.I):
        return False
    return ctx == "body" or re.search(rf"\b{re.escape(ctx)}\b", note, re.I) is not None


def score_run(run_dir: Path, key: Dict) -> Dict:
    text = (run_dir / "text.txt").read_text(encoding="utf-8")
    res = json.loads((run_dir / "result.json").read_text(encoding="utf-8"))
    line_ctx = _collect()._checks().parse_structure(text)["line_ctx"]
    planted, unlocated = [], []
    for e in key["errors"]:
        span = locate(text, e["as_written"])
        if span is None:
            unlocated.append(e["id"])
            continue
        line = line_of(text, span[0])
        ctx, num = line_ctx[line] if line < len(line_ctx) else ("body", None)
        planted.append({**e, "start": span[0], "end": span[1], "line": line, "ctx": ctx, "num": num})

    def match(marks: List[Dict]) -> Tuple[Dict[str, str], List[Dict]]:
        """Each mark claims at most one planted error: the one it overlaps most; else, for a
        structural error not yet caught, the one its note names; else one on its line. A mark
        quoting a whole paragraph cannot take credit for every planted error inside it, and a
        mark on the other half of one pair cannot take credit for a different pair on its line
        while that pair's own mark names it."""
        caught: Dict[str, str] = {}
        used = set()
        placed = [(i, f) for i, f in enumerate(marks) if f.get("start") is not None]
        for i, f in placed:
            overlaps = [(min(f["end"], p["end"]) - max(f["start"], p["start"]), p) for p in planted
                        if f["start"] < p["end"] and p["start"] < f["end"]]
            if overlaps:
                caught.setdefault(max(overlaps, key=lambda x: x[0])[1]["id"], "overlap")
                used.add(i)
        for rule in ("named", "same line"):
            for i, f in placed:
                if i in used or (rule == "named" and f.get("category") not in LOOSE):
                    continue
                for p in planted:
                    if p["id"] in caught or p["category"] not in LOOSE:
                        continue
                    if (names(f.get("note") or "", p["ctx"], p["num"]) if rule == "named"
                            else line_of(text, f["start"]) == p["line"]):
                        caught[p["id"]] = rule
                        used.add(i)
                        break
        return caught, [f for i, f in enumerate(marks) if i not in used]

    readers = res["findings"]
    code = res.get("code", [])
    out = {"run": res["run"], "document": key["document"], "variant": res["variant"], "model": res["model"],
           "effort": res["effort"], "complete": res["complete"], "planted": len(planted),
           "unlocated_key_items": unlocated, "usage": res["usage"]}
    for name, marks in (("readers", readers), ("code", code), ("merged", readers + code)):
        caught, extras = match(marks)
        by_cat: Dict[str, List[int]] = {}
        by_pos: Dict[str, List[int]] = {}
        for p in planted:
            for d, k in ((by_cat, p["category"]), (by_pos, p.get("position", "?"))):
                d.setdefault(k, [0, 0])
                d[k][1] += 1
                d[k][0] += p["id"] in caught
        out[name] = {"caught": len(caught), "missed": [p["id"] for p in planted if p["id"] not in caught],
                     "by_category": by_cat, "by_position": by_pos, "extras": len(extras),
                     "extra_marks": [{k: f.get(k) for k in ("where", "quote", "fix", "note", "source")} for f in extras]}
    return out


def table(scores: List[Dict]) -> str:
    rows = ["| Document | Variant | Model | Complete | Caught (readers) | Caught (+ code) | Extras | Tokens | Output | Cost |",
            "| --- | --- | --- | --- | --- | --- | --- | --- | --- | --- |"]
    for s in sorted(scores, key=lambda s: (s["document"], s["variant"], s["model"])):
        u = s["usage"]
        c = cost(u, s["model"])
        rows.append(f"| {s['document']} | {s['variant']} | {s['model']} | {'yes' if s['complete'] else 'NO'} | "
                    f"{s['readers']['caught']}/{s['planted']} | {s['merged']['caught']}/{s['planted']} | "
                    f"{s['readers']['extras']} | {u.get('total', u.get('harness_total', 0)):,} | {u.get('output', 0):,} | "
                    f"{'$%.2f' % c if c is not None else '-'} |")
    return "\n".join(rows)


def summary(scores: List[Dict]) -> str:
    """One row per variant and model across every document scored."""
    groups: Dict[Tuple[str, str], List[Dict]] = {}
    for s in scores:
        groups.setdefault((s["variant"], s["model"]), []).append(s)
    rows = ["| Variant | Model | Documents | Caught | Missed by category | Extras | Mean tokens | Mean cost |",
            "| --- | --- | --- | --- | --- | --- | --- | --- |"]
    for (v, m), ss in sorted(groups.items()):
        caught = sum(s["readers"]["caught"] for s in ss)
        planted = sum(s["planted"] for s in ss)
        missed: Dict[str, int] = {}
        for s in ss:
            for cat, (c, n) in s["readers"]["by_category"].items():
                if n - c:
                    missed[cat] = missed.get(cat, 0) + n - c
        toks = [s["usage"].get("total", s["usage"].get("harness_total", 0)) for s in ss]
        costs = [c for c in (cost(s["usage"], s["model"]) for s in ss) if c is not None]
        rows.append(f"| {v} | {m} | {len(ss)} | {caught}/{planted} | "
                    f"{', '.join(f'{k} {n}' for k, n in sorted(missed.items())) or '-'} | "
                    f"{sum(s['readers']['extras'] for s in ss)} | {sum(toks) // len(toks):,} | "
                    f"{'$%.2f' % (sum(costs) / len(costs)) if costs else '-'} |")
    return "\n".join(rows)


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Score proofreading runs against a planted-error key.")
    ap.add_argument("--key")
    ap.add_argument("--run", action="append", default=[])
    ap.add_argument("--table", help="score every collected run in this runs folder")
    ap.add_argument("--keys", help="with --table: the folder of <document>.key.json files")
    ap.add_argument("--json", help="write the full scores here")
    a = ap.parse_args(argv)
    scores = []
    if a.table:
        keys = {p.name[:-len(".key.json")]: json.loads(p.read_text(encoding="utf-8"))
                for p in Path(a.keys).glob("*.key.json")}
        for run in sorted(Path(a.table).iterdir()):
            if not (run / "result.json").is_file():
                continue
            doc = json.loads((run / "run.json").read_text(encoding="utf-8"))["document"]
            stem = re.sub(r"\.(docx|pdf|md|txt)$", "", doc)
            if stem in keys:
                scores.append(score_run(run, keys[stem]))
    else:
        key = json.loads(Path(a.key).read_text(encoding="utf-8"))
        scores = [score_run(Path(r), key) for r in a.run]
    print(table(scores))
    print()
    print(summary(scores))
    if a.json:
        Path(a.json).write_text(json.dumps(scores, indent=1, ensure_ascii=False), encoding="utf-8")
    return 0


if __name__ == "__main__":
    sys.exit(main())
