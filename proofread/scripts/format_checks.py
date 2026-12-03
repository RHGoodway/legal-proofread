"""The proofreader's formatting check: what a Word document's formatting says that its text does
not, read from the file's XML (no Word).

    python format_checks.py "<document.docx>" ["<text.txt>"]

The reader is given plain text, so it cannot see bold, fonts, highlighting or hidden runs. This
check reads them, and marks a place only where it departs from the document's own convention,
never from a house style: a defined term not bold where the document's other definitions are, a
heading unlike its sibling headings, a paragraph set by hand in another font (the pasted-in-Arial
case), stray italics or underlining, highlighting left in, struck-through words the proofread
did not read, and hidden text. A convention is at least MIN_EXAMPLES examples with at least
CONVENTION of them agreeing; below that a check says nothing.

Hidden text is marked wherever it is, convention or not: a run Word hides, a colour too close to
its background to be read, or a size too small to be read. A reader of the Word document does not
see it, but the text given to the proofreader carries it as ordinary words, so it is where an
instruction aimed at an AI would be put.

The document is read once, by `docx_text.py`, which gives each run its formatting as Word shows it
and its place in the text; the text it gives must be the text proofread, or nothing is marked.
Each mark is placed in that text (`start`, `end`), on the words concerned. Words Word's Find
cannot see (hidden text) or that are not in the text at all (struck text) carry an `anchor`: the
nearest visible words, where the Word copy puts the comment.

The check reads the document and invents nothing. Where it cannot be sure, it says nothing.
"""
from __future__ import annotations

import importlib.util
import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from pathlib import Path
from typing import Dict, List, Optional, Tuple

HERE = Path(__file__).resolve().parent

MIN_EXAMPLES = 4        # a convention needs at least this many examples
CONVENTION = 0.8        # ... and at least this share of them agreeing
CONTRAST = 1.5          # text below this contrast ratio with its background is hidden
TINY = 5                # half-points: text of 2.5pt or less is hidden
BODY_LETTERS = 200      # letters of body text needed before its font is the convention
ANCHOR = 80             # characters: the most of the visible words a comment is anchored on
LONG_SPAN = 5           # words: an italic or underlined stretch this long in body text is marked
CATEGORIES = ("formatting", "hidden text")

SYMBOL_FONTS = {"symbol", "wingdings", "wingdings 2", "wingdings 3", "webdings", "segoe ui symbol",
                "ms gothic", "ms mincho", "cambria math", "zapf dingbats", "marlett"}
LATIN = ("inter alia", "mutatis mutandis", "pro rata", "bona fide", "prima facie", "ultra vires",
         "res judicata", "obiter", "ratio decidendi", "per se", "ad hoc", "de minimis", "ex parte",
         "sic", "et seq", "ibid", "supra", "infra", "pari passu", "quantum meruit", "force majeure",
         "contra proferentem", "ejusdem generis", "status quo", "vice versa", "per curiam", "dicta")
_HIGHLIGHT_OFF = (None, "", "none")
_NO_FILL = (None, "", "auto", "FFFFFF", "ffffff")

_mods: Dict[str, object] = {}


def _load(name: str, path: Path):
    """Load a module by path once (a re-executed module breaks exception identity)."""
    if name not in _mods:
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        _mods[name] = mod
    return _mods[name]


def docx_text():
    return _load("proofread_docx_text", HERE / "docx_text.py")


# ---------------------------------------------------------------------------
# The document's paragraphs, as docx_text.py reads them, placed in the run's text
# ---------------------------------------------------------------------------

def _rgb(h) -> Optional[Tuple[int, int, int]]:
    if not h or not re.fullmatch(r"[0-9A-Fa-f]{6}", h[:6]):
        return None
    return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)


def contrast(a: Tuple[int, int, int], b: Tuple[int, int, int]) -> float:
    def lum(c):
        ch = [v / 255 for v in c]
        ch = [v / 12.92 if v <= 0.03928 else ((v + 0.055) / 1.055) ** 2.4 for v in ch]
        return 0.2126 * ch[0] + 0.7152 * ch[1] + 0.0722 * ch[2]
    la, lb = lum(a), lum(b)
    return (max(la, lb) + 0.05) / (min(la, lb) + 0.05)


def paragraphs(lines: List[Dict], spans: List, text: str) -> List[Dict]:
    """Each paragraph docx_text.py read, with its formatting record, and each run read from the
    document with its formatting and its place in the text (None where it is not in the text:
    struck, or a deleted change). Word's own list numbers carry no formatting and are left out."""
    kept = [sp[0] for sp in spans if sp is not None]
    ends = {start: (kept[n + 1] - 1 if n + 1 < len(kept) else len(text)) for n, start in enumerate(kept)}
    paras = []
    for ln, sp in zip(lines, spans):
        p = dict(ln["para"])
        p["start"] = sp[0] if sp is not None else None
        p["text"] = text[sp[0]:ends[sp[0]]] if sp is not None else ""
        runs = []
        for j, seg in enumerate(ln["segs"]):
            if "fmt" not in seg:
                continue
            at = sp[1][j] if sp is not None else None
            runs.append({"text": seg["text"], **seg["fmt"], "struck": bool(seg.get("struck")),
                         "start": at, "end": None if at is None else min(at + len(seg["text"]), ends[sp[0]])})
        p["runs"] = runs
        paras.append(p)
    return paras


# ---------------------------------------------------------------------------
# Helpers over placed paragraphs
# ---------------------------------------------------------------------------

def _placed(p: Dict) -> bool:
    return p.get("start") is not None


def _usable(p: Dict) -> bool:
    """A paragraph placed in the text, and not a drafting note or placeholder in square brackets
    (a template's "[HEADING]", or "[Prayer: Particulars of Claim only]" in italics): those are the
    drafter's to replace, and their formatting is the template's way of saying so."""
    if not _placed(p):
        return False
    if "note" not in p:
        body = re.sub(r"^[ \t]*(?:\(?[A-Za-z0-9]{1,4}[.)][ \t]+)?", "", p["text"]).strip()
        p["note"] = body.startswith("[") and body.endswith("]") and body.count("[") == 1
    return not p["note"]


def _chars(p: Dict) -> List[Tuple[int, str, Dict]]:
    """(offset in the text, character, its run) for every character of the paragraph in the text."""
    out = []
    for r in p["runs"]:
        if r.get("start") is None:
            continue
        for k in range(r["end"] - r["start"]):
            out.append((r["start"] + k, r["text"][k], r))
    return out


def _letters(chars) -> list:
    return [c for c in chars if c[1].isalpha()]


def _all(chars, key: str) -> bool:
    ls = _letters(chars)
    return bool(ls) and all(c[2]["props"].get(key) for c in ls)


def _share(chars, pred) -> float:
    ls = _letters(chars)
    return sum(1 for c in ls if pred(c)) / len(ls) if ls else 0.0


def _caps(chars) -> bool:
    ls = _letters(chars)
    return bool(ls) and all(c[1].isupper() or c[2]["props"].get("caps") for c in ls)


def _dominant(values: List) -> Tuple[Optional[object], float]:
    if not values:
        return None, 0.0
    v, n = Counter(values).most_common(1)[0]
    return v, n / len(values)


def _spans(chars, pred) -> List[Tuple[int, int]]:
    """Stretches of characters meeting `pred`, joined across whitespace between them."""
    spans: List[List[int]] = []
    for off, ch, r in chars:
        if ch.isspace():
            continue
        if pred((off, ch, r)):
            if spans and spans[-1][2] and all(c.isspace() for c in _between(chars, spans[-1][1], off)):
                spans[-1][1] = off + 1
            else:
                spans.append([off, off + 1, True])
        elif spans:
            spans[-1][2] = False
    return [(s, e) for s, e, _ in spans]


def _between(chars, a: int, b: int) -> str:
    return "".join(ch for off, ch, _ in chars if a <= off < b)


def _word_at(text: str, i: int) -> Tuple[int, int]:
    s = e = i
    while s > 0 and text[s - 1].isalnum():
        s -= 1
    while e < len(text) and text[e].isalnum():
        e += 1
    return s, e


def _mark(text: str, s: int, e: int, category: str, note: str, anchor=None) -> Dict:
    m = {"source": "code", "category": category, "quote": text[s:e], "fix": "", "note": note,
         "start": s, "end": e}
    if anchor and tuple(anchor) != (s, e):
        m["anchor"] = list(anchor)
    return m


def _trim(text: str, s: int, e: int) -> Tuple[int, int]:
    while s < e and text[s].isspace():
        s += 1
    while e > s and text[e - 1].isspace():
        e -= 1
    return s, e


# ---------------------------------------------------------------------------
# The checks
# ---------------------------------------------------------------------------

_OPEN, _CLOSE = "\"“", "\"”"
_MEANS = r"(?:means|shall mean|has the meaning|have the meaning|shall have the meaning|includes|shall include)\b"
_DEF_AFTER = re.compile(r"[\"“]([^\"“”\n]{1,80})[\"”]\s*,?\s*" + _MEANS)
_DEF_PAREN = re.compile(r"\((?:[^()\"“”\n]{0,40}?)[\"“]([^\"“”\n]{1,80})[\"”]\)")
_LEAD = r"^[ \t]*(?:(?:\d{1,3}(?:\.\d{1,3})*\.?|\([a-z]{1,4}\))[ \t]+)?"
_DEF_BARE = re.compile(_LEAD + r"([A-Z][\w\-’']*(?:[ ](?:[A-Z][\w\-’']*|of|and|the|in|to|for|or|on|by))*)"
                       r"\s+(?:means|shall mean|has the meaning)\b")
_DEF_QUOTED_START = re.compile(_LEAD + r"[\"“]")


def definitions(paras: List[Dict], text: str) -> List[Dict]:
    """Every place a term is defined: in quotes before "means" and the like, in quotes in brackets,
    and at the start of a definitions-list paragraph without quotes."""
    found = []
    for p in paras:
        if not _usable(p) or p["heading"]:
            continue
        chars = {off: (ch, r) for off, ch, r in _chars(p)}
        line, base = p["text"], p["start"]

        def rec(s, e, quoted, listed):
            cs = [(o, chars[o][0], chars[o][1]) for o in range(s, e) if o in chars]
            if _letters(cs):
                found.append({"term": text[s:e], "start": s, "end": e, "quoted": quoted, "list": listed,
                              "bold": _all(cs, "b")})
        start_q = _DEF_QUOTED_START.match(line)
        for m in _DEF_AFTER.finditer(line):
            rec(base + m.start(1), base + m.end(1), True, bool(start_q) and m.start() == start_q.end() - 1)
        for m in _DEF_PAREN.finditer(line):
            rec(base + m.start(1), base + m.end(1), True, False)
        m = _DEF_BARE.match(line)
        if m:
            rec(base + m.start(1), base + m.end(1), False, True)
    return found


def check_definitions(defs: List[Dict], text: str) -> List[Dict]:
    out = []
    for listed in (True, False):
        group = [d for d in defs if d["list"] == listed]
        bold = [d for d in group if d["bold"]]
        if len(group) >= MIN_EXAMPLES and len(bold) / len(group) >= CONVENTION:
            for d in group:
                if not d["bold"]:
                    out.append(_mark(text, d["start"], d["end"], "formatting",
                                     f"\"{d['term']}\" is not bold where it is defined; the document's other "
                                     f"{len(bold)} definitions are."))
        if listed:
            quoted = [d for d in group if d["quoted"]]
            if len(group) >= MIN_EXAMPLES and len(quoted) / len(group) >= CONVENTION:
                for d in group:
                    if not d["quoted"]:
                        out.append(_mark(text, d["start"], d["end"], "formatting",
                                         f"{d['term']} is defined without quotation marks; the document's other "
                                         f"{len(quoted)} definitions put the term in quotes."))
    return out


def _profile(p: Dict) -> Dict:
    chars = _chars(p)
    ls = _letters(chars)
    return {"bold": _all(chars, "b"), "italic": _all(chars, "i"), "underline": _all(chars, "u"),
            "capitals": _caps(chars),
            "font": _dominant([c[2]["props"]["font"] for c in ls])[0],
            "size": _dominant([c[2]["props"]["sz"] for c in ls])[0]}


def _describe(feature: str, value) -> str:
    if feature == "font":
        return f"in {value}"
    if feature == "size":
        return f"{value / 2:g}pt"
    return {"bold": "bold", "italic": "in italics", "underline": "underlined",
            "capitals": "in capitals"}[feature] if value else \
        {"bold": "not bold", "italic": "not in italics", "underline": "not underlined",
         "capitals": "not in capitals"}[feature]


def check_headings(paras: List[Dict], text: str, body_style: Optional[str]) -> List[Dict]:
    out = []
    groups: Dict[str, List[Dict]] = {}
    for p in paras:
        if _usable(p) and p["heading"] and not p["in_table"] and _letters(_chars(p)):
            groups.setdefault(p["style"], []).append(p)
    conventions = []
    for sid, ps in groups.items():
        if len(ps) < MIN_EXAMPLES:
            continue
        profs = [_profile(p) for p in ps]
        conv = {}
        for feat in ("bold", "italic", "underline", "capitals", "font", "size"):
            v, share = _dominant([pr[feat] for pr in profs])
            if share >= CONVENTION:
                conv[feat] = v
        conventions.append((ps[0]["style_name"], len(ps), conv))
        for p, pr in zip(ps, profs):
            odd = [f for f, v in conv.items() if pr[f] != v]
            if odd:
                s, e = _trim(text, p["start"], p["start"] + len(p["text"]))
                was = ", ".join(_describe(f, pr[f]) for f in odd)
                usual = ", ".join(_describe(f, conv[f]) for f in odd)
                out.append(_mark(text, s, e, "formatting",
                                 f"This heading is {was}; the document's other \"{ps[0]['style_name']}\" headings "
                                 f"are {usual}."))
    # A paragraph shaped like a heading, set by hand in the body style, between the document's
    # headings: before the first are the title and parties, after the last the signature blocks.
    at = [i for i, p in enumerate(paras) if p["heading"] and _usable(p)]
    for i, p in enumerate(paras):
        if not at or not at[0] < i < at[-1] or not _usable(p) or p["heading"] or p["in_table"] or p["in_box"]:
            continue
        if p["style"] != body_style and not p["default_style"]:   # the body's style, or Word's plain one
            continue
        line = p["text"].strip()
        chars = _chars(p)
        if not _letters(chars) or len(line.split()) > 12 or line[-1:] in ".;:,":
            continue
        pr = _profile(p)
        if not pr["bold"]:
            continue
        for name, n, conv in conventions:
            if conv.get("bold") and all(pr[f] == conv[f] for f in ("capitals", "size") if f in conv):
                s, e = _trim(text, p["start"], p["start"] + len(p["text"]))
                out.append(_mark(text, s, e, "formatting",
                                 f"Set as a heading by hand, in the body style \"{p['style_name']}\"; the "
                                 f"document's other {n} headings like it are in the \"{name}\" style."))
                break
    return out


def check_fonts(paras: List[Dict], text: str) -> List[Dict]:
    out = []
    contexts: Dict[str, List] = {"body": [], "table": []}
    for p in paras:
        if not _usable(p) or p["heading"] or p["in_box"]:
            continue
        for c in _letters(_chars(p)):
            contexts["table" if p["in_table"] else "body"].append(
                (c[2]["props"]["font"], c[2]["props"]["sz"]))
    conv = {}
    for k, vals in contexts.items():
        if len(vals) < BODY_LETTERS:
            continue
        f, fs = _dominant([v[0] for v in vals])
        z, zs = _dominant([v[1] for v in vals])
        conv[k] = (f if fs >= CONVENTION else None, z if zs >= CONVENTION else None)
    for p in paras:
        if not _usable(p) or p["heading"] or p["in_box"]:
            continue
        # A table has a convention of its own, or none: it is never held to the body text's.
        cf, cz = conv.get("table" if p["in_table"] else "body") or (None, None)
        if cf is None and cz is None:
            continue
        chars = _chars(p)
        title = p["jc"] == "center" or (_all(chars, "b") and len(p["text"].split()) <= 12)
        bad, what = [], set()
        for r in p["runs"]:
            if r.get("start") is None or not any(ch.isalpha() for ch in r["text"]):
                continue
            if r["props"].get("vert") in ("superscript", "subscript"):
                continue
            font, size = r["props"]["font"], r["props"]["sz"]
            if font.lower() in SYMBOL_FONTS or size <= TINY:   # text too small to read is hidden text
                continue
            f_bad = "font" in r["direct"] and cf and font != cf and font != r["style"]["font"]
            z_bad = ("sz" in r["direct"] and cz and not title and abs(size - cz) >= 2
                     and abs(size - r["style"]["sz"]) >= 2)
            if f_bad or z_bad:
                bad.append(r)
                what.add((font if f_bad else None, size if z_bad else None))
        if not bad:
            continue
        s, e = _trim(text, bad[0]["start"], bad[-1]["end"])
        fonts = sorted({f for f, _ in what if f})
        sizes = sorted({z for _, z in what if z})
        set_as = " and ".join(x for x in (", ".join(fonts), ", ".join(f"{z / 2:g}pt" for z in sizes)) if x)
        usual = " ".join(x for x in ((cf if fonts else ""), (f"{cz / 2:g}pt" if sizes else "")) if x)
        out.append(_mark(text, s, e, "formatting",
                         f"Set by hand in {set_as}; the document's {'table' if p['in_table'] else 'body'} text "
                         f"is {usual}. Pasted text often brings its own font."))
    return out


def _exempt_span(line: str, a: int, b: int) -> bool:
    """A case name, a Latin phrase, a quotation or a title: italics a lawyer means."""
    words = line[a:b]
    around = line[max(0, a - 4):min(len(line), b + 4)]
    if re.search(r"\sv\.?\s", around) or re.search(r"\bv\.?\s", words):
        return True
    low = words.lower().strip(" .,;:()")
    if any(low == x or low.startswith(x + " ") for x in LATIN):
        return True
    if (a > 0 and line[a - 1] in _OPEN + "'‘") or (b < len(line) and line[b:b + 1] in _CLOSE + "'’"):
        return True
    toks = [t for t in re.findall(r"[A-Za-z][\w'’-]*", words) if len(t) > 3]
    return bool(toks) and sum(t[0].isupper() for t in toks) / len(toks) >= 0.6


def check_emphasis(paras: List[Dict], text: str, defs: List[Dict], amended: bool) -> List[Dict]:
    """Stray italics and underlining (and bold that changes inside a word)."""
    out = []
    feats = [("i", "italics")] + ([] if amended else [("u", "underlining")])
    # A change of formatting inside a word.
    for p in paras:
        if not _usable(p):
            continue
        chars = _chars(p)
        done = set()
        for (o1, c1, r1), (o2, c2, r2) in zip(chars, chars[1:]):
            if o2 != o1 + 1 or not (c1.isalnum() and c2.isalnum()) or r1 is r2:
                continue
            what = [name for key, name in [("b", "bold")] + feats
                    if bool(r1["props"].get(key)) != bool(r2["props"].get(key))]
            if what:
                s, e = _word_at(text, o2)
                if (s, e) not in done:
                    done.add((s, e))
                    out.append(_mark(text, s, e, "formatting",
                                     f"The {' and '.join(what)} stops or starts inside the word \"{text[s:e]}\"."))
    # A paragraph mostly in italics, or underlined, where the others of its style are not.
    for key, name in feats:
        by_style: Dict[str, List[Tuple[Dict, bool]]] = {}
        for p in paras:
            if not _usable(p) or p["heading"] or p["in_table"] or len(p["text"].split()) < 4:
                continue
            chars = _chars(p)
            by_style.setdefault(p["style"], []).append(
                (p, _share(chars, lambda c: c[2]["props"].get(key) and not c[2]["link"]) >= CONVENTION))
        for sid, ps in by_style.items():
            marked = [p for p, on in ps if on]
            if len(ps) < MIN_EXAMPLES or not marked or len(marked) / len(ps) > 1 - CONVENTION:
                continue
            for p in marked:
                line = p["text"].lstrip()
                if p["indented"] or line[:1] in _OPEN + "'‘":
                    continue
                s, e = _trim(text, p["start"], p["start"] + len(p["text"]))
                out.append(_mark(text, s, e, "formatting",
                                 f"This paragraph is in {name}; the other {len(ps) - len(marked)} paragraphs in "
                                 f"its style are not."))
                p.setdefault("whole", set()).add(key)
    # Long stretches of italics or underlining inside a paragraph.
    for p in paras:
        if not _usable(p) or p["heading"]:
            continue
        chars = _chars(p)
        for key, name in feats:
            if key in p.get("whole", ()):
                continue
            for s, e in _spans(chars, lambda c: c[2]["props"].get(key) and not c[2]["link"]):
                if len(text[s:e].split()) < LONG_SPAN:
                    continue
                a, b = s - p["start"], e - p["start"]
                if _exempt_span(p["text"], a, b):
                    continue
                out.append(_mark(text, s, e, "formatting",
                                 f"{len(text[s:e].split())} words in {name} in the body text: not a case name, a "
                                 f"Latin phrase, a title or a quotation."))
    # A defined term in italics where the document's defined terms are not.
    terms = sorted({d["term"].strip() for d in defs if len(d["term"].strip()) > 1}, key=len, reverse=True)
    if terms:
        pat = re.compile(r"\b(?:" + "|".join(re.escape(t) for t in terms) + r")\b")
        defined_at = {(d["start"], d["end"]) for d in defs}
        uses = []
        for p in paras:
            if not _usable(p) or p["heading"] or "i" in p.get("whole", ()):
                continue
            chars = {o: (ch, r) for o, ch, r in _chars(p)}
            for m in pat.finditer(p["text"]):
                s, e = p["start"] + m.start(), p["start"] + m.end()
                if (s, e) in defined_at:
                    continue
                cs = [(o, chars[o][0], chars[o][1]) for o in range(s, e) if o in chars]
                uses.append((s, e, _all(cs, "i")))
        italic = [u for u in uses if u[2]]
        if len(uses) >= MIN_EXAMPLES and italic and len(italic) / len(uses) <= 1 - CONVENTION:
            for s, e, _ in italic:
                out.append(_mark(text, s, e, "formatting",
                                 f"The defined term \"{text[s:e]}\" is in italics here; the document's other "
                                 f"{len(uses) - len(italic)} uses of its defined terms are not."))
    return out


def check_highlight(paras: List[Dict], text: str) -> List[Dict]:
    out = []
    for p in paras:
        if not _placed(p):
            continue

        def lit(c):
            pr = c[2]["props"]
            return pr.get("highlight") not in _HIGHLIGHT_OFF or (not p["in_table"] and pr.get("shd") not in _NO_FILL)
        for s, e in _spans(_chars(p), lit):
            r = next(r for r in p["runs"] if r.get("start") is not None and r["start"] <= s < r["end"])
            colour = r["props"].get("highlight")
            how = f"highlighted in {colour}" if colour not in _HIGHLIGHT_OFF else "shaded"
            out.append(_mark(text, s, e, "formatting",
                             f"Left {how}: remove it, or complete the placeholder, before the document goes out."))
    return out


def _anchor(paras: List[Dict], text: str, i: int, pos: int, hidden) -> Optional[Tuple[int, int]]:
    """The nearest words Word shows: in the paragraph before `pos`, then after it, then the last
    visible words of an earlier paragraph."""
    def stretches(p):
        out: List[List[int]] = []
        for off, ch, r in _chars(p):
            if hidden(r):
                continue
            if out and out[-1][1] == off:
                out[-1][1] = off + 1
            else:
                out.append([off, off + 1])
        return [_trim(text, a, b) for a, b in out]
    if _placed(paras[i]):
        st = stretches(paras[i])
        before = [(a, min(b, pos)) for a, b in st if a < pos][-1:]
        for s, e in before + [x for x in st if x[0] >= pos][:1]:
            s, e = _trim(text, s, e)
            if e > s:
                return _near(text, s, e, before and (s, e) == before[0])
    for j in range(i - 1, -1, -1):
        if _placed(paras[j]):
            st = [x for x in stretches(paras[j]) if x[1] > x[0]]
            if st:
                return _near(text, *st[-1], True)
    return None


def _near(text: str, s: int, e: int, ends_at_mark: bool) -> Tuple[int, int]:
    """At most ANCHOR characters of a stretch, whole words, from the end nearest the mark."""
    if e - s <= ANCHOR:
        return s, e
    if ends_at_mark:
        a = text.find(" ", e - ANCHOR, e)
        return _trim(text, a if a > 0 else e - ANCHOR, e)
    b = text.rfind(" ", s, s + ANCHOR)
    return _trim(text, s, b if b > s else s + ANCHOR)


def _vanished(r: Dict) -> bool:
    pr = r["props"]
    return bool(pr.get("vanish")) and not pr.get("specVanish") and not pr.get("webHidden")


def check_hidden(paras: List[Dict], text: str) -> List[Dict]:
    out = []
    for i, p in enumerate(paras):
        if not _placed(p):
            continue
        back = _rgb(p["page"]) or (255, 255, 255)
        for fill in (p["cell_fill"], p["fill"]):
            back = _rgb(fill) or back

        def why(r) -> Optional[str]:
            pr = r["props"]
            if _vanished(r):
                return "hidden"
            if pr["sz"] <= TINY:
                return f"{pr['sz'] / 2:g}pt"
            fg = pr["color"]
            bg = _rgb(pr.get("shd")) or back
            if fg is not None and contrast(fg, bg) < CONTRAST:
                return "white" if fg == (255, 255, 255) and bg == (255, 255, 255) else \
                    f"coloured #{'%02X%02X%02X' % fg} on #{'%02X%02X%02X' % bg}"
            return None
        chars = _chars(p)
        for s, e in _spans(chars, lambda c: why(c[2]) is not None):
            hows = sorted({why(r) for off, _, r in chars if s <= off < e and why(r)})
            vanish = "hidden" in hows
            label = "; ".join("set as hidden text" if h == "hidden" else f"text {h}" for h in hows)
            anchor = _anchor(paras, text, i, s, _vanished) if vanish else None
            words = text[s:e]
            shown = words if len(words) <= 300 else words[:300] + "..."
            out.append(_mark(text, s, e, "hidden text",
                             f"HIDDEN TEXT ({label}): \"{shown}\". A reader of the Word document does not see "
                             "these words, but the proofread read them as ordinary text. Hidden text in a "
                             "counterparty's draft is where an instruction aimed at an AI would be put: read it, "
                             "and ask why it is there.", anchor=anchor))
    return out


def check_struck(paras: List[Dict], text: str) -> List[Dict]:
    """Words struck through, which the proofread did not read, in a document with no amendments."""
    out = []
    for i, p in enumerate(paras):
        groups: List[List[Dict]] = []
        prev = False
        for r in p["runs"]:
            if r.get("struck"):
                if prev:
                    groups[-1].append(r)
                else:
                    groups.append([r])
            prev = bool(r.get("struck")) or (prev and not r["text"].strip())
        for g in groups:
            words = "".join(r["text"] for r in g).strip()
            if not any(ch.isalnum() for ch in words):
                continue
            pos = None
            if _placed(p):
                k = p["runs"].index(g[0])
                pos = next((r["end"] for r in reversed(p["runs"][:k]) if r.get("start") is not None),
                           p["start"])
            anchor = _anchor(paras, text, i, pos if pos is not None else 0, lambda r: False)
            if anchor is None:
                continue
            shown = words if len(words) <= 300 else words[:300] + "..."
            out.append(_mark(text, anchor[0], anchor[1], "formatting",
                             f"Struck through, so the proofread did not read it: \"{shown}\". The document has no "
                             "other amendments; if the words should stand, remove the strikethrough and proofread "
                             "again."))
    return out


# ---------------------------------------------------------------------------
# Whether the document is amended: an amended statement of case (its title or an endorsement says
# so), or tracked changes. Struck text is then an amendment, not a slip.
# ---------------------------------------------------------------------------

_SOC = r"(particulars|defence|reply|claim|counterclaim|statement of case|points of|response|" \
       r"schedule|summary grounds|grounds|details of claim|application)"
_TITLE = re.compile(r"^\s*((?:re-\s*)*amended)\s+.*" + _SOC, re.I)
_ENDORSE = re.compile(r"^\s*((?:re-\s*)*amended)\b.*\b(order|cpr|rule 17|dated|consent|pursuant|permission)\b", re.I)


def amended(lines: List[Dict]) -> bool:
    """Whether the document says it is amended (a title such as "Amended Particulars of Claim", or
    an endorsement of the amendment), or carries tracked changes outside those lines."""
    header, said = set(), False
    for i, ln in enumerate(lines):
        line = "".join(s["text"] for s in ln["segs"]).strip()
        if len(line) > 300 or not line:
            continue
        if _ENDORSE.match(line) or (_TITLE.match(line) and len(line) < 120):
            header.add(i)
            said = True
    return said or any(s.get("tracked") for i, ln in enumerate(lines) if i not in header for s in ln["segs"])


# ---------------------------------------------------------------------------

def run(docx: Path, text: str) -> Dict:
    """The formatting marks for a Word document whose text (as docx_text.py read it for the
    proofread) is `text`."""
    docx = Path(docx)
    dt = docx_text()
    try:
        lines = dt.paragraphs(docx, formatting=True)
    except (OSError, KeyError, zipfile.BadZipFile, ET.ParseError) as ex:
        return {"checked": False, "why": f"the Word file could not be read ({type(ex).__name__})", "marks": []}
    spans: List = []
    if dt.text_from(lines, spans=spans) != text:
        return {"checked": False, "why": "the document's text is not the text that was proofread (it has "
                                         "changed since)", "marks": []}
    paras = paragraphs(lines, spans, text)
    # A style that is a heading only by its outline level is a heading only if its paragraphs
    # are short: numbered body paragraphs in many templates carry an outline level too.
    lengths: Dict[str, List[int]] = {}
    for p in paras:
        if p["heading"] == "outline" and _usable(p) and p["text"].strip():
            lengths.setdefault(p["style"], []).append(len(p["text"].split()))
    for p in paras:
        if p["heading"] == "outline":
            ws = sorted(lengths.get(p["style"], [0]))
            p["heading"] = "outline" if ws[len(ws) // 2] <= 12 else None
    is_amended = amended(lines)
    body = Counter()
    for p in paras:
        if _usable(p) and not p["heading"] and not p["in_table"] and not p["in_box"]:
            body[p["style"]] += len(_letters(_chars(p)))
    body_style = body.most_common(1)[0][0] if body else None
    defs = definitions(paras, text)
    marks = (check_hidden(paras, text) + check_definitions(defs, text)
             + check_headings(paras, text, body_style) + check_fonts(paras, text)
             + check_emphasis(paras, text, defs, is_amended) + check_highlight(paras, text)
             + ([] if is_amended else check_struck(paras, text)))
    seen, out = set(), []
    for m in sorted(marks, key=lambda m: (m["start"], m["end"])):
        key = (m["start"], m["end"], m["note"])
        if key not in seen:
            seen.add(key)
            out.append(m)
    return {"checked": True, "hidden": sum(m["category"] == "hidden text" for m in out),
            "marks": out}


def text_of(docx: Path) -> str:
    """The text prepare.py gives the reader for a Word document: prepare.py's own."""
    return _load("proofread_prepare", HERE / "prepare.py").load_text(Path(docx))


if __name__ == "__main__":
    doc = Path(sys.argv[1])
    t = Path(sys.argv[2]).read_text(encoding="utf-8") if len(sys.argv) > 2 else text_of(doc)
    print(json.dumps(run(doc, t), indent=1, ensure_ascii=False))
