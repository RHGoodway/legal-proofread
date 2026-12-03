"""The operative text of a Word document, as the proofreader's reader is given it.

Read from the document's own XML, not inferred: tracked insertions are kept and tracked deletions
dropped (the text as it would stand with every change accepted), struck-through text is dropped,
and the paragraph numbers Word generates from its numbering are put back in front of each
paragraph. The spacing is kept exactly as written, since a doubled space or a space before a comma
is itself an error.

`labels`, when a list, receives [start, end] in the returned text of each number Word generates:
those numbers are not in Word's own text, so the Word copy must never search for one.

For the formatting check (`format_checks.py`), `paragraphs(path, formatting=True)` also gives each
run its formatting as Word shows it, and each paragraph what it is (its style, whether a heading,
where it sits); `text_from(paras, spans=...)` says where each run lands in the text. A reading that
does not ask for them is exactly as before.
"""
from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

_W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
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


# ---------------------------------------------------------------------------
# Word formatting, for the formatting check. Read only when paragraphs(path, formatting=True)
# asks; nothing here changes the text.
# ---------------------------------------------------------------------------

_FMT_TOGGLES = ("b", "i", "caps", "smallCaps", "vanish", "specVanish", "webHidden", "strike", "dstrike")
_THEME_COLOUR = {"background1": "lt1", "text1": "dk1", "background2": "lt2", "text2": "dk2",
                 "hyperlink": "hlink", "followedHyperlink": "folHlink"}


def _hex_rgb(h) -> Optional[Tuple[int, int, int]]:
    try:
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except (TypeError, ValueError, IndexError):
        return None


def _fmt_props(rpr) -> dict:
    """The character formatting one `w:rPr` sets, and only what it sets."""
    out: dict = {}
    if rpr is None:
        return out
    for t in _FMT_TOGGLES:
        v = _toggle(rpr, t)
        if v is not None:
            out[t] = v
    u = rpr.find(_W + "u")
    if u is not None:
        out["u"] = (u.get(_W + "val") or "single") != "none"
    c = rpr.find(_W + "color")
    if c is not None:
        out["color"] = (c.get(_W + "val"), c.get(_W + "themeColor"), c.get(_W + "themeTint"),
                        c.get(_W + "themeShade"))
    sz = rpr.find(_W + "sz")
    if sz is not None and (sz.get(_W + "val") or "").isdigit():
        out["sz"] = int(sz.get(_W + "val"))
    f = rpr.find(_W + "rFonts")
    if f is not None:
        theme = f.get(_W + "asciiTheme") or f.get(_W + "hAnsiTheme")
        name = f.get(_W + "ascii") or f.get(_W + "hAnsi")
        if theme:
            out["font"] = ("theme", theme)
        elif name:
            out["font"] = name
    for tag, key in (("highlight", "highlight"), ("vertAlign", "vert")):
        el = rpr.find(_W + tag)
        if el is not None:
            out[key] = el.get(_W + "val")
    s = rpr.find(_W + "shd")
    if s is not None:
        out["shd"] = s.get(_W + "fill")
    return out


class _Format:
    """Each run's formatting as Word shows it (Word's defaults, the paragraph style's chain, the
    character style's chain, then the run's own), with theme fonts and colours resolved, and what
    each paragraph is (its style, whether a heading, where it sits)."""

    def __init__(self, zf, root):
        self.styles: dict = {}
        self.defaults: dict = {}
        self.default_para = "Normal"
        try:
            sroot = ET.fromstring(zf.read("word/styles.xml"))
        except KeyError:
            sroot = None
        if sroot is not None:
            self.defaults = _fmt_props(sroot.find(f"{_W}docDefaults/{_W}rPrDefault/{_W}rPr"))
            for st in sroot.findall(_W + "style"):
                name = st.find(_W + "name")
                based = st.find(_W + "basedOn")
                ppr = st.find(_W + "pPr")
                ol = ppr.find(_W + "outlineLvl") if ppr is not None else None
                self.styles[st.get(_W + "styleId")] = {
                    "name": name.get(_W + "val") if name is not None else st.get(_W + "styleId"),
                    "based": based.get(_W + "val") if based is not None else None,
                    "fmt": _fmt_props(st.find(_W + "rPr")),
                    "outline": int(ol.get(_W + "val")) if ol is not None and (ol.get(_W + "val") or "").isdigit()
                    else None}
                if st.get(_W + "type") == "paragraph" and st.get(_W + "default") in ("1", "true", "on"):
                    self.default_para = st.get(_W + "styleId")
        self.fonts: dict = {}
        self.colours: dict = {}
        theme = next((n for n in zf.namelist() if re.fullmatch(r"word/theme/theme\d*\.xml", n)), None)
        if theme:
            troot = ET.fromstring(zf.read(theme))
            for kind in ("major", "minor"):
                latin = troot.find(f".//{_A}{kind}Font/{_A}latin")
                if latin is not None and latin.get("typeface"):
                    self.fonts[kind] = latin.get("typeface")
            scheme = troot.find(f".//{_A}clrScheme")
            for ch in (scheme if scheme is not None else []):
                for v in ch:
                    self.colours[ch.tag.split("}")[-1]] = v.get("val") if v.tag == _A + "srgbClr" else v.get("lastClr")
        bg = root.find(_W + "background")
        self.page = bg.get(_W + "color") if bg is not None else None

    def _chain(self, sid) -> list:
        out, seen = [], set()
        while sid and sid in self.styles and sid not in seen:
            seen.add(sid)
            out.insert(0, self.styles[sid])
            sid = self.styles[sid]["based"]
        return out

    def _resolve(self, props: dict) -> dict:
        out = dict(props)
        f = props.get("font")
        if isinstance(f, tuple):
            f = self.fonts.get("major" if f[1].startswith("major") else "minor") or "Calibri"
        out["font"] = f or "Times New Roman"
        out["sz"] = props.get("sz", 20)
        out["color"] = self._colour(props.get("color"))
        return out

    def _colour(self, c):
        if not c:
            return None
        val, theme, tint, shade = c
        rgb = _hex_rgb(self.colours.get(_THEME_COLOUR.get(theme, theme)) if theme else val)
        if rgb is None or (not theme and (val or "").lower() == "auto"):
            return None
        if tint and _hex_rgb(tint + "0000"):
            t = int(tint, 16) / 255
            rgb = tuple(round(v * t + 255 * (1 - t)) for v in rgb)
        if shade and _hex_rgb(shade + "0000"):
            s = int(shade, 16) / 255
            rgb = tuple(round(v * s) for v in rgb)
        return rgb

    def run(self, sid, run, link: bool) -> dict:
        rpr = run.find(_W + "rPr")
        rs = rpr.find(_W + "rStyle") if rpr is not None else None
        style = dict(self.defaults)
        for st in self._chain(sid) + self._chain(rs.get(_W + "val") if rs is not None else None):
            style.update(st["fmt"])
        direct = _fmt_props(rpr)
        props = dict(style)
        props.update(direct)
        return {"props": self._resolve(props), "style": self._resolve(style), "direct": sorted(direct),
                "link": link}

    def para(self, p, sid, cell_fill, in_table: bool, in_box: bool) -> dict:
        ppr = p.find(_W + "pPr")
        get = (lambda tag: ppr.find(_W + tag)) if ppr is not None else (lambda tag: None)
        ol, jc, ind, shd = get("outlineLvl"), get("jc"), get("ind"), get("shd")
        chain = self._chain(sid)
        if any(re.fullmatch(r"heading \d", (st["name"] or "").lower()) for st in chain):
            heading = "name"
        elif ol is not None and (ol.get(_W + "val") or "").isdigit():
            heading = "outline" if int(ol.get(_W + "val")) < 9 else None
        else:
            heading = "outline" if any(st["outline"] is not None and st["outline"] < 9 for st in chain) else None
        left = (ind.get(_W + "left") or ind.get(_W + "start")) if ind is not None else None
        return {"style": sid, "style_name": self.styles.get(sid, {}).get("name", sid),
                "default_style": sid == self.default_para, "heading": heading,
                "jc": jc.get(_W + "val") if jc is not None else None,
                "indented": bool(left and left.lstrip("-").isdigit() and int(left) > 0),
                "fill": shd.get(_W + "fill") if shd is not None else None, "cell_fill": cell_fill,
                "in_table": in_table, "in_box": in_box, "page": self.page}


# ---------------------------------------------------------------------------
# The document as paragraphs, and its operative text
# ---------------------------------------------------------------------------

def paragraphs(path: "str | Path", formatting: bool = False) -> List[dict]:
    """The document as paragraphs: each a list of segments (text, struck, tracked) and the number
    Word generates for it, if any. With `formatting`, each segment read from a run also carries
    `fmt` (its formatting as Word shows it, as its styles set it, and which properties the run sets
    itself, and whether it is in a hyperlink), and each paragraph a `para` (its style, whether a
    heading, its alignment and indent, its shading, and whether it is in a table or a text box).
    Nothing else changes."""
    with zipfile.ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        styles = _styles(zf)
        numberer = _Numberer(*_numbering(zf))
        fmtx = _Format(zf, root) if formatting else None
    defaults = styles.get("__defaults__", {})
    out: List[dict] = []
    fstyle: List[Optional[str]] = [None]   # the paragraph's own style for the formatting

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

    def walk(el, pstyle, tracked, segs, nested, link=False):
        for ch in el:
            tag = ch.tag
            if tag == _MC_FALLBACK or tag in (_W + "pPr", _W + "rPr", _W + "instrText"):
                continue
            if tag == _W + "p":
                nested.append(ch)
            elif tag in (_W + "ins", _W + "moveTo"):
                walk(ch, pstyle, "ins", segs, nested, link)
            elif tag in (_W + "del", _W + "moveFrom"):
                walk(ch, pstyle, "del", segs, nested, link)
            elif tag == _W + "r":
                text = run_text(ch, nested)
                if text:
                    segs.append({"text": text, "struck": struck(pstyle, ch), "tracked": tracked})
                    if fmtx is not None:
                        segs[-1]["fmt"] = fmtx.run(fstyle[0], ch, link)
            else:
                walk(ch, pstyle, tracked, segs, nested, link or tag == _W + "hyperlink")

    def emit(p, where=(None, False, False)):
        ppr = p.find(_W + "pPr")
        ps = ppr.find(_W + "pStyle") if ppr is not None else None
        pstyle = ps.get(_W + "val") if ps is not None else "Normal"
        if fmtx is not None:
            fstyle[0] = ps.get(_W + "val") if ps is not None else fmtx.default_para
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
        if fmtx is not None:
            out[-1]["para"] = fmtx.para(p, fstyle[0], *where)
        for sub in nested:
            emit(sub, (where[0], where[1], True))

    def blocks(container, cell_fill=None, in_table=False):
        for ch in container:
            if ch.tag == _W + "p":
                emit(ch, (cell_fill, in_table, False))
            elif ch.tag == _W + "tc":
                shd = ch.find(f"{_W}tcPr/{_W}shd")
                blocks(ch, shd.get(_W + "fill") if shd is not None else None, True)
            elif ch.tag in (_W + "tbl", _W + "tr"):
                blocks(ch, cell_fill, True)
            elif ch.tag in (_W + "sdt", _W + "sdtContent", _W + "customXml", _W + "txbxContent"):
                blocks(ch, cell_fill, in_table)

    blocks(root.find(_W + "body"))
    return out


def text_from(paras: List[dict], labels: Optional[List[List[int]]] = None,
              spans: Optional[List[Any]] = None) -> str:
    """The operative text of paragraphs read by `paragraphs`. `spans`, when a list, receives one
    entry per paragraph: None for a paragraph not in the text, else (its start, [each segment's
    start in the text, or None for a segment not in it])."""
    out: List[str] = []
    pos = 0
    for para in paras:
        keep, first, src = [], None, []
        for i, s in enumerate(para["segs"]):
            if s["tracked"] == "del" or s["struck"]:
                continue
            if first is None:
                first = i
            keep.append(s["text"])
            src.append(i)
        text = "".join(keep)
        if text.strip() or not para["segs"]:
            text = text.rstrip()
            number = para["number"]
            if labels is not None and number and first == 0 and text.startswith(number):
                labels.append([pos, pos + len(number)])
            if spans is not None:
                at: List[Optional[int]] = [None] * len(para["segs"])
                cum = 0
                for i, piece in zip(src, keep):
                    at[i] = pos + cum
                    cum += len(piece)
                spans.append((pos, at))
            out.append(text)
            pos += len(text) + 1
        elif spans is not None:
            spans.append(None)
    return "\n".join(out)


def operative_text(path: "str | Path", labels: Optional[List[List[int]]] = None) -> str:
    """Every tracked deletion and struck word out, every tracked insertion in, spacing as written."""
    return text_from(paragraphs(path), labels)
