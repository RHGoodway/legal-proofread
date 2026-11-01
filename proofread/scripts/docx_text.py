"""The operative text of a Word document, as the proofreader's reader is given it.

Read from the document's own XML, not inferred: tracked insertions are kept and tracked deletions
dropped (the text as it would stand with every change accepted), struck-through text is dropped,
and the paragraph numbers Word generates from its numbering are put back in front of each
paragraph. The spacing is kept exactly as written, since a doubled space or a space before a comma
is itself an error.

`labels`, when a list, receives [start, end] in the returned text of each number Word generates:
those numbers are not in Word's own text, so the Word copy must never search for one.
"""
from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_MC_FALLBACK = "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback"


def _toggle(rpr, tag) -> Optional[bool]:
    """A Word on/off property: None when absent, else whether it is on."""
    if rpr is None:
        return None
    el = rpr.find(_W + tag)
    if el is None:
        return None
    return el.get(_W + "val", "true").lower() not in ("0", "false", "off", "none")


def _strike(rpr) -> Dict[str, bool]:
    out: Dict[str, bool] = {}
    for tag in ("strike", "dstrike"):
        v = _toggle(rpr, tag)
        if v is not None:
            out[tag] = v
    return out


def _numpr(el) -> Optional[Tuple[Optional[str], Optional[int]]]:
    if el is None:
        return None
    nid = el.find(_W + "numId")
    lvl = el.find(_W + "ilvl")
    return (nid.get(_W + "val") if nid is not None else None,
            int(lvl.get(_W + "val", "0")) if lvl is not None else None)


def _styles(zf) -> dict:
    """styleId -> {based, rpr, numpr}. Strike set in a style is as real as strike on the run."""
    styles: dict = {}
    try:
        root = ET.fromstring(zf.read("word/styles.xml"))
    except KeyError:
        return {"__defaults__": {}}
    d = root.find(f"{_W}docDefaults/{_W}rPrDefault/{_W}rPr")
    styles["__defaults__"] = _strike(d)
    for st in root.findall(_W + "style"):
        based = st.find(_W + "basedOn")
        ppr = st.find(_W + "pPr")
        styles[st.get(_W + "styleId")] = {
            "based": based.get(_W + "val") if based is not None else None,
            "rpr": _strike(st.find(_W + "rPr")),
            "numpr": _numpr(ppr.find(_W + "numPr") if ppr is not None else None),
        }
    return styles


def _style_chain(styles, sid, key) -> dict:
    """Merge a property dict down a basedOn chain, base first."""
    chain, seen = [], set()
    while sid and sid in styles and sid not in seen:
        seen.add(sid)
        chain.append(styles[sid])
        sid = styles[sid].get("based")
    merged: dict = {}
    for st in reversed(chain):
        merged.update(st.get(key) or {})
    return merged


def _numbering(zf):
    """numId -> (abstractId, {ilvl: startOverride}); abstractId -> {ilvl: (start, fmt, text)}."""
    try:
        root = ET.fromstring(zf.read("word/numbering.xml"))
    except KeyError:
        return {}, {}
    abstracts: dict = {}
    for a in root.findall(_W + "abstractNum"):
        levels = {}
        for lvl in a.findall(_W + "lvl"):
            start, fmt, txt = lvl.find(_W + "start"), lvl.find(_W + "numFmt"), lvl.find(_W + "lvlText")
            levels[int(lvl.get(_W + "ilvl", "0"))] = (
                int(start.get(_W + "val", "1")) if start is not None else 1,
                fmt.get(_W + "val", "decimal") if fmt is not None else "decimal",
                txt.get(_W + "val", "") if txt is not None else "")
        abstracts[a.get(_W + "abstractNumId")] = levels
    nums: dict = {}
    for n in root.findall(_W + "num"):
        aid = n.find(_W + "abstractNumId")
        overrides = {}
        for ov in n.findall(_W + "lvlOverride"):
            so = ov.find(_W + "startOverride")
            if so is not None:
                overrides[int(ov.get(_W + "ilvl", "0"))] = int(so.get(_W + "val", "1"))
        nums[n.get(_W + "numId")] = (aid.get(_W + "val") if aid is not None else None, overrides)
    return nums, abstracts


def _format_num(n: int, fmt: str) -> Optional[str]:
    if fmt in ("decimal", "decimalZero"):
        return str(n) if fmt == "decimal" else f"{n:02d}"
    if fmt in ("lowerLetter", "upperLetter"):
        s, k = "", n
        while k > 0:
            k, r = divmod(k - 1, 26)
            s = chr(97 + r) + s
        return s if fmt == "lowerLetter" else s.upper()
    if fmt in ("lowerRoman", "upperRoman"):
        vals = [(1000, "m"), (900, "cm"), (500, "d"), (400, "cd"), (100, "c"), (90, "xc"),
                (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")]
        s, k = "", n
        for v, sym in vals:
            while k >= v:
                s += sym
                k -= v
        return s if fmt == "lowerRoman" else s.upper()
    return None  # bullets and unusual formats carry no number


class _Numberer:
    """Word's list numbers, which are not in the text. Lists sharing an abstract definition
    continue each other unless a num restarts a level."""

    def __init__(self, nums, abstracts):
        self.nums, self.abstracts = nums, abstracts
        self.counters: dict = {}
        self.started: set = set()

    def label(self, numpr) -> Optional[str]:
        if not numpr or not numpr[0] or numpr[0] == "0" or numpr[0] not in self.nums:
            return None
        nid, ilvl = numpr[0], numpr[1] or 0
        aid, overrides = self.nums[nid]
        levels = self.abstracts.get(aid) or {}
        if ilvl not in levels:
            return None
        ctr = self.counters.setdefault(aid, {})
        if (nid, ilvl) not in self.started and ilvl in overrides:
            ctr[ilvl] = overrides[ilvl] - 1
        self.started.add((nid, ilvl))
        ctr[ilvl] = ctr.get(ilvl, levels[ilvl][0] - 1) + 1
        for deeper in [k for k in ctr if k > ilvl]:
            del ctr[deeper]
        text = levels[ilvl][2]
        for lv in range(ilvl + 1):
            if f"%{lv + 1}" in text:
                start, fmt, _ = levels.get(lv, (1, "decimal", ""))
                val = _format_num(ctr.get(lv, start), fmt)
                if val is None:
                    return None
                text = text.replace(f"%{lv + 1}", val)
        return text or None


def _child_paragraphs(el) -> list:
    """Paragraphs nested inside an element (text boxes), skipping Word's duplicate fallback copy."""
    found = []

    def rec(e):
        for ch in e:
            if ch.tag == _MC_FALLBACK:
                continue
            if ch.tag == _W + "p":
                found.append(ch)
            else:
                rec(ch)
    rec(el)
    return found


def paragraphs(path: "str | Path") -> List[dict]:
    """The document as paragraphs: each a list of segments (text, struck, tracked) and the number
    Word generates for it, if any."""
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        styles = _styles(zf)
        numberer = _Numberer(*_numbering(zf))
    defaults = styles.get("__defaults__", {})
    out: List[dict] = []

    def struck(pstyle, run) -> bool:
        rpr = run.find(_W + "rPr")
        props = dict(defaults)
        props.update(_style_chain(styles, pstyle, "rpr"))
        rs = rpr.find(_W + "rStyle") if rpr is not None else None
        if rs is not None:
            props.update(_style_chain(styles, rs.get(_W + "val"), "rpr"))
        props.update(_strike(rpr))
        return bool(props.get("strike") or props.get("dstrike"))

    def run_text(run, nested) -> str:
        parts = []
        for ch in run:  # direct children only: a text box's text is its own paragraph
            if ch.tag in (_W + "t", _W + "delText"):
                parts.append(ch.text or "")
            elif ch.tag == _W + "tab":
                parts.append("\t")
            elif ch.tag in (_W + "br", _W + "cr"):
                parts.append("\n")
            elif ch.tag == _W + "noBreakHyphen":
                parts.append("-")
        nested.extend(_child_paragraphs(run))
        return "".join(parts)

    def walk(el, pstyle, tracked, segs, nested):
        for ch in el:
            tag = ch.tag
            if tag == _MC_FALLBACK or tag in (_W + "pPr", _W + "rPr", _W + "instrText"):
                continue
            if tag == _W + "p":
                nested.append(ch)
            elif tag in (_W + "ins", _W + "moveTo"):
                walk(ch, pstyle, "ins", segs, nested)
            elif tag in (_W + "del", _W + "moveFrom"):
                walk(ch, pstyle, "del", segs, nested)
            elif tag == _W + "r":
                text = run_text(ch, nested)
                if text:
                    segs.append({"text": text, "struck": struck(pstyle, ch), "tracked": tracked})
            else:
                walk(ch, pstyle, tracked, segs, nested)

    def emit(p):
        ppr = p.find(_W + "pPr")
        ps = ppr.find(_W + "pStyle") if ppr is not None else None
        pstyle = ps.get(_W + "val") if ps is not None else "Normal"
        numpr = _numpr(ppr.find(_W + "numPr")) if ppr is not None else None
        if not numpr or numpr[0] is None:
            # Numbering set by the paragraph style; a level given on the paragraph still wins.
            sid, seen = pstyle, set()
            while sid and sid in styles and sid not in seen:
                seen.add(sid)
                snum = styles[sid].get("numpr")
                if snum and snum[0]:
                    own = numpr[1] if numpr else None
                    numpr = (snum[0], own if own is not None else snum[1])
                    break
                sid = styles[sid].get("based")
        segs: list = []
        nested: list = []
        walk(p, pstyle, None, segs, nested)
        label = numberer.label(numpr) if numpr else None
        if label:
            segs[:0] = [{"text": label, "struck": False, "tracked": None},
                        {"text": " ", "struck": False, "tracked": None}]
        out.append({"segs": segs, "number": label})
        for sub in nested:
            emit(sub)

    def blocks(container):
        for ch in container:
            if ch.tag == _W + "p":
                emit(ch)
            elif ch.tag in (_W + "tbl", _W + "tr", _W + "tc", _W + "sdt", _W + "sdtContent",
                            _W + "customXml", _W + "txbxContent"):
                blocks(ch)

    blocks(root.find(_W + "body"))
    return out


def operative_text(path: "str | Path", labels: Optional[List[List[int]]] = None) -> str:
    """Every tracked deletion and struck word out, every tracked insertion in, spacing as written."""
    out: List[str] = []
    pos = 0
    for para in paragraphs(path):
        keep, first = [], None
        for i, s in enumerate(para["segs"]):
            if s["tracked"] == "del" or s["struck"]:
                continue
            if first is None:
                first = i
            keep.append(s["text"])
        text = "".join(keep)
        if text.strip() or not para["segs"]:
            text = text.rstrip()
            number = para["number"]
            if labels is not None and number and first == 0 and text.startswith(number):
                labels.append([pos, pos + len(number)])
            out.append(text)
            pos += len(text) + 1
    return "\n".join(out)
