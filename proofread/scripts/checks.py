"""The proofreader's deterministic checks: what code can be sure of, at no token cost.

Clause and paragraph numbering, amounts in words against figures, and weekdays against dates (with
impossible dates). Checks of references, defined terms, repeated words, spacing and brackets were
tried and dropped: they added nothing to the reader, and a reference check misfired on letters and
memos that cite another document's clauses. Each finding carries its place in the text (`start`,
`end`).

The checks read the text they are given and invent nothing. Where a check cannot be sure, it says
nothing; the reader covers what code cannot.
"""
from __future__ import annotations

import calendar
import datetime as _dt
import re
from typing import Dict, List, Optional, Tuple

# ---------------------------------------------------------------------------
# Lines and numbering
# ---------------------------------------------------------------------------

MONTHS = ["january", "february", "march", "april", "may", "june", "july", "august",
          "september", "october", "november", "december"]
_MONTH_RE = "|".join(m.capitalize() for m in MONTHS)
WEEKDAYS = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"]

# A typed number at the start of a line: "9.3<tab>", "9.3 The", "12.<tab>", "12<tab>".
# A bare "12 " is not a number unless a tab or a full stop follows it, so "1 March 2026"
# at the start of a line is a date, not clause 1. A full stop after a bare number must be
# followed by a space or tab, so a reference such as "3.1(a)" at the start of a table cell
# is not read as clause 3.
_NUM = re.compile(r"^[ \t]*(\d{1,3}(?:\.\d{1,3})+)\.?[ \t]+(?=\S)|^[ \t]*(\d{1,3})(?:\.[ \t]+|\t+)(?=\S)")
_ITEM = re.compile(r"^[ \t]*\(([a-z]{1,5})\)[ \t]+(?=\S)")
_SCHEDULE = re.compile(r"^[ \t]*(?:schedule|appendix|annex)[ \t]+(\d{1,2}|[A-Z])\b", re.I)
_ROMAN = ["i", "ii", "iii", "iv", "v", "vi", "vii", "viii", "ix", "x", "xi", "xii", "xiii",
          "xiv", "xv", "xvi", "xvii", "xviii", "xix", "xx"]


def lines_with_offsets(text: str) -> List[Tuple[int, str]]:
    out, pos = [], 0
    for ln in text.split("\n"):
        out.append((pos, ln))
        pos += len(ln) + 1
    return out


def _finding(text: str, start: int, end: int, category: str, note: str, fix: str = "") -> Dict:
    return {"source": "code", "category": category, "quote": text[start:end], "fix": fix,
            "note": note, "start": start, "end": end}


def _fmt(num: Tuple[int, ...]) -> str:
    return ".".join(str(n) for n in num)


def _expected_after(prev: Optional[Tuple[int, ...]]) -> List[Tuple[int, ...]]:
    if prev is None:
        return [(1,), (1, 1)]
    opts = [prev + (1,)]
    for k in range(len(prev) - 1, -1, -1):
        opts.append(prev[:k] + (prev[k] + 1,))
    return opts


def parse_structure(text: str) -> Dict:
    """Numbered lines in their contexts (the body, then each schedule), with the lettered
    and roman items under each number. Read by the checks, and by collect.py for each mark's place."""
    contexts: Dict[str, List[Dict]] = {"body": []}
    ctx = "body"
    items_under: Dict[Tuple[str, Tuple[int, ...]], List[Dict]] = {}
    current: Optional[Tuple[int, ...]] = None
    line_ctx: List[Tuple[str, Optional[Tuple[int, ...]]]] = []
    for off, ln in lines_with_offsets(text):
        sm = _SCHEDULE.match(ln)
        if sm and len(ln.strip()) < 80:
            ctx = f"schedule {sm.group(1).upper()}"
            contexts.setdefault(ctx, [])
            current = None
        m = _NUM.match(ln)
        if m:
            raw = m.group(1) or m.group(2)
            tail = ln[m.end():m.end() + 12].strip().lower()
            if not any(tail.startswith(mo) for mo in MONTHS):
                num = tuple(int(x) for x in raw.split("."))
                s = off + ln.index(raw)
                contexts[ctx].append({"num": num, "start": s, "end": s + len(raw),
                                      "line_start": off, "line": ln})
                current = num
        else:
            im = _ITEM.match(ln)
            if im and current is not None:
                s = off + ln.index("(" + im.group(1) + ")")
                items_under.setdefault((ctx, current), []).append(
                    {"label": im.group(1), "start": s, "end": s + len(im.group(1)) + 2})
        line_ctx.append((ctx, current))
    return {"contexts": contexts, "items": items_under, "line_ctx": line_ctx}


def check_numbering(text: str, st: Dict) -> List[Dict]:
    out: List[Dict] = []
    for ctx, nums in st["contexts"].items():
        seen: Dict[Tuple[int, ...], int] = {}
        prev = None
        for n in nums:
            num = n["num"]
            if num in seen:
                out.append(_finding(text, n["start"], n["end"], "numbering",
                                    f"{_fmt(num)} is used twice in the {ctx}"))
            elif num not in _expected_after(prev):
                exp = " or ".join(_fmt(e) for e in _expected_after(prev)[:3])
                out.append(_finding(text, n["start"], n["end"], "numbering",
                                    f"{_fmt(num)} follows {_fmt(prev) if prev else 'the start'} "
                                    f"in the {ctx}; expected {exp}"))
            seen[num] = n["start"]
            prev = num
    for (ctx, num), items in st["items"].items():
        out += _check_items(text, items, f"{_fmt(num)} in the {ctx}")
    return out


def _check_items(text: str, items: List[Dict], where: str) -> List[Dict]:
    """Lettered items (a), (b)... and roman items (i), (ii)... under one number."""
    out: List[Dict] = []
    alpha_prev: Optional[str] = None
    roman_prev: Optional[int] = None
    alpha_seen: set = set()
    roman_seen: set = set()
    for it in items:
        lab = it["label"]
        if lab in _ROMAN and len(lab) > 1:
            roman = True
        elif lab == "i":
            roman = alpha_prev != "h"
        elif lab in ("v", "x"):
            roman = roman_prev is not None and alpha_prev != chr(ord(lab) - 1)
        else:
            roman = False
        if roman:
            idx = _ROMAN.index(lab)
            if idx in roman_seen:
                out.append(_finding(text, it["start"], it["end"], "numbering",
                                    f"({lab}) is used twice under {where}"))
            elif idx != (0 if roman_prev is None else roman_prev + 1):
                exp = _ROMAN[0 if roman_prev is None else roman_prev + 1]
                out.append(_finding(text, it["start"], it["end"], "numbering",
                                    f"({lab}) under {where}; expected ({exp})"))
            roman_seen.add(idx)
            roman_prev = idx
            continue
        if len(lab) != 1:
            continue
        if lab in alpha_seen:
            out.append(_finding(text, it["start"], it["end"], "numbering",
                                f"({lab}) is used twice under {where}"))
        elif (alpha_prev is None and lab != "a") or (alpha_prev is not None and ord(lab) != ord(alpha_prev) + 1):
            exp = "a" if alpha_prev is None else chr(ord(alpha_prev) + 1)
            out.append(_finding(text, it["start"], it["end"], "numbering",
                                f"({lab}) under {where}; expected ({exp})"))
        alpha_seen.add(lab)
        alpha_prev = lab
        roman_prev, roman_seen = None, set()   # a new letter starts a new roman list
    return out


# ---------------------------------------------------------------------------
# Amounts and dates
# ---------------------------------------------------------------------------

_UNITS = {w: i for i, w in enumerate("zero one two three four five six seven eight nine ten eleven twelve "
                                      "thirteen fourteen fifteen sixteen seventeen eighteen nineteen".split())}
_TENS = {w: 10 * (i + 2) for i, w in enumerate("twenty thirty forty fifty sixty seventy eighty ninety".split())}
_SCALES = {"hundred": 100, "thousand": 1000, "million": 10 ** 6, "billion": 10 ** 9}
_NUMBER_WORDS = set(_UNITS) | set(_TENS) | set(_SCALES) | {"and"}
_TRAILERS = re.compile(r"\s+(pounds?(\s+sterling)?|sterling|per\s+cent|percent|(business\s+|working\s+|calendar\s+)?days?|"
                       r"months?|years?|weeks?|hours?)\s*$", re.I)


def words_to_number(words: str) -> Optional[int]:
    toks = re.split(r"[\s\-,]+", words.strip().lower())
    toks = [t for t in toks if t]
    if not toks or any(t not in _NUMBER_WORDS for t in toks) or toks[0] == "and":
        return None
    total, cur = 0, 0
    for t in toks:
        if t == "and":
            continue
        if t in _UNITS:
            cur += _UNITS[t]
        elif t in _TENS:
            cur += _TENS[t]
        elif t == "hundred":
            cur = (cur or 1) * 100
        else:
            total += (cur or 1) * _SCALES[t]
            cur = 0
    return total + cur


_FIG_WORDS = re.compile(r"(£\s?)?(\d[\d,]*)(?:\.(\d{2}))?\s*\(([A-Za-z][A-Za-z\s\-,]*?)\)")
_WORDS_FIG = re.compile(r"\b([A-Za-z][A-Za-z\s\-]*?)\s*\((£\s?)?(\d[\d,]*)(?:\.(\d{2}))?\)")


def check_amounts(text: str) -> List[Dict]:
    out = []
    for m in _FIG_WORDS.finditer(text):
        words = _TRAILERS.sub("", m.group(4))
        words = re.sub(r"\s+and\s+[a-z\s\-]+pence\s*$", "", words, flags=re.I)
        n = words_to_number(words)
        fig = int(m.group(2).replace(",", ""))
        if n is not None and n != fig:
            out.append(_finding(text, m.start(), m.end(), "consistency",
                                f"the figure {m.group(2)} and the words \"{m.group(4).strip()}\" differ"))
    for m in _WORDS_FIG.finditer(text):
        lead = m.group(1).split()
        tail = []
        for w in reversed(lead):
            if w.lower().strip(",") in _NUMBER_WORDS or re.fullmatch(r"[a-z]+-[a-z]+", w.lower()):
                tail.insert(0, w)
            else:
                break
        if not tail:
            continue
        n = words_to_number(" ".join(tail))
        fig = int(m.group(3).replace(",", ""))
        if n is not None and n != fig:
            s = m.start(1) + m.group(1).rfind(tail[0])
            out.append(_finding(text, s, m.end(), "consistency",
                                f"the words \"{' '.join(tail)}\" and the figure {m.group(3)} differ"))
    return out


_DATE = re.compile(
    r"\b(?:(" + "|".join(w.capitalize() for w in WEEKDAYS) + r"),?\s+(?:the\s+)?)?"
    r"(\d{1,2})(?:st|nd|rd|th)?(?:\s+of)?\s+(" + _MONTH_RE + r"),?\s+(\d{4})\b")


def check_dates(text: str) -> List[Dict]:
    out = []
    for m in _DATE.finditer(text):
        day, month, year = int(m.group(2)), MONTHS.index(m.group(3).lower()) + 1, int(m.group(4))
        if day < 1 or day > calendar.monthrange(year, month)[1]:
            out.append(_finding(text, m.start(), m.end(), "consistency",
                                f"{m.group(3)} {year} has no day {day}"))
            continue
        if m.group(1):
            actual = WEEKDAYS[_dt.date(year, month, day).weekday()]
            if actual != m.group(1).lower():
                out.append(_finding(text, m.start(), m.end(), "consistency",
                                    f"{day} {m.group(3)} {year} was a {actual.capitalize()}, "
                                    f"not a {m.group(1)}", fix=m.group(0).replace(m.group(1), actual.capitalize(), 1)))
    return out


# ---------------------------------------------------------------------------

def run(text: str) -> List[Dict]:
    st = parse_structure(text)
    found = check_numbering(text, st) + check_amounts(text) + check_dates(text)
    seen, out = set(), []
    for f in sorted(found, key=lambda f: (f["start"], f["end"])):
        key = (f["start"], f["end"], f["note"])
        if key not in seen:
            seen.add(key)
            out.append(f)
    return out


if __name__ == "__main__":
    import json
    import sys
    t = open(sys.argv[1], encoding="utf-8").read()
    print(json.dumps(run(t), indent=1, ensure_ascii=False))
