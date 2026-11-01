"""Prepare a proofreading run: read the document and write a Workflow script that carries the whole
text to the reader. The deterministic checks run later, in collect.py.

    python prepare.py "<document>"
    python prepare.py --install        # once on each machine, then start a new Claude Code session

A Word document is read from its own XML (`docx_text.py`): its operative text, tracked changes
accepted and struck text out, with Word's clause numbers in front of each paragraph. The spacing
is kept as written, since a doubled space or a space before a comma is itself an error. A .md or
.txt file is read as it is.

Writes `<runs>/<stamp>-<document>/` with `workflow.js` (run it with the Workflow tool's
scriptPath), `text.txt` (the text the reader was given) and `run.json`. The run folder carries
the document's text: keep `.proofread-runs/` out of version control.

The reader is the agent type `legal-proofreader`: the structured-output tool and nothing else.
Its definition is `../agents/legal-proofreader.md`; Claude Code reads it from the user's
`~/.claude/agents/` when a session starts. A run is refused while the installed copy is missing
or differs, and is never given the Workflow's own reader instead, which carries every tool and
connected service of the session.
"""
from __future__ import annotations

import argparse
import datetime as _dt
import hashlib
import importlib.util
import json
import re
import shutil
import sys
from pathlib import Path
from typing import Dict, List, Optional

HERE = Path(__file__).resolve().parent
SKILL = HERE.parent
TEMPLATE = HERE / "proofread.workflow.js"
PLACEHOLDER = "/*@DATA@*/null"

# The reader as validated: Opus at effort high, one reader for the whole document, however long.
# At high, Opus caught every planted error in five runs of a 3,842-word witness statement, and 74
# of 75 in a 38,223-word share purchase agreement read whole. Splitting that agreement in two did
# worse and cost more, losing a pair of figures that straddled the split. A longer document is
# still read whole, and findings.md says it is beyond what has been validated.
MODEL = "opus"
EFFORT = "high"
LONGEST_VALIDATED = 38223   # words

READER = "legal-proofreader"
READER_DEFINITION = SKILL / "agents" / f"{READER}.md"
CLAUDE_HOME = Path.home() / ".claude"
AGENTS_HOME = CLAUDE_HOME / "agents"
SKILLS_HOME = CLAUDE_HOME / "skills"

_mods: Dict[str, object] = {}


def _load(name: str, path: Path):
    """Load a module by path once."""
    if name not in _mods:
        spec = importlib.util.spec_from_file_location(name, path)
        mod = importlib.util.module_from_spec(spec)
        sys.modules[name] = mod
        spec.loader.exec_module(mod)
        _mods[name] = mod
    return _mods[name]


def docx_text():
    return _load("proofread_docx_text", HERE / "docx_text.py")


def _definition(path: Path) -> str:
    return path.read_text(encoding="utf-8").replace("\r\n", "\n")


def install() -> List[Path]:
    """Copy the reader into the user's agents folder, and the skill into the user's skills folder
    (unless the skill is already running from there)."""
    AGENTS_HOME.mkdir(parents=True, exist_ok=True)
    reader = AGENTS_HOME / READER_DEFINITION.name
    shutil.copyfile(READER_DEFINITION, reader)
    done = [reader]
    target = SKILLS_HOME / "proofread"
    if SKILL.resolve() != target.resolve():
        shutil.copytree(SKILL, target, dirs_exist_ok=True,
                        ignore=shutil.ignore_patterns("__pycache__", ".proofread-runs"))
        done.append(target)
    return done


def check_reader() -> None:
    """Refuse a run the reader cannot serve: no installed copy, or one that is not this text. A copy
    in the working folder's own .claude/agents would be read in place of the user's."""
    want = _definition(READER_DEFINITION)
    fix = f"`python \"{HERE / 'prepare.py'}\" --install`"
    for where in (Path.cwd() / ".claude" / "agents", AGENTS_HOME):
        f = where / READER_DEFINITION.name
        if not f.is_file():
            continue
        if _definition(f) != want:
            raise SystemExit(f"prepare: {f} is not this skill's reader. "
                             + (f"Run {fix}" if where == AGENTS_HOME else "Remove that copy")
                             + ", then start a new session.")
        if where == AGENTS_HOME:
            return
    raise SystemExit(f"prepare: the reader `{READER}` is not installed. Run {fix}, then start a new session: "
                     "Claude Code reads agent definitions when a session starts.")


def load_text(path: Path, labels: Optional[List[List[int]]] = None) -> str:
    """The text the reader is given. For a Word document, `labels` (when a list) receives where
    each clause number Word generates sits in it: the Word copy must not search for one."""
    suffix = path.suffix.lower()
    if suffix in (".md", ".txt"):
        return path.read_text(encoding="utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
    if suffix != ".docx":
        raise SystemExit(f"prepare: {path.name}: only .docx, .md and .txt are proofread")
    return docx_text().operative_text(path, labels=labels)


def render(data: Dict) -> str:
    template = TEMPLATE.read_text(encoding="utf-8")
    if template.count(PLACEHOLDER) != 1:
        raise SystemExit("prepare: the template's data placeholder is missing or repeated")
    # ASCII only: every other character is a \\u escape that JavaScript decodes at run time, so the
    # reader gets the document's own characters while the script shows nothing hidden (soft
    # hyphens, zero-width spaces, line separators) in the Workflow tool's approval dialog.
    script = template.replace(PLACEHOLDER, json.dumps(data, ensure_ascii=True))
    if not script.isascii():
        raise SystemExit("prepare: the template carries a non-ASCII character")
    return script


def prepare(document: Path, runs: Optional[Path] = None, label: Optional[str] = None) -> Path:
    check_reader()
    document = Path(document).resolve()
    labels: List[List[int]] = []
    text = load_text(document, labels)
    if not text.strip():
        raise SystemExit(f"prepare: {document.name}: no text was read")
    data = {
        "document": document.name, "source": str(document), "variant": "whole",
        "sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(),
        "model": MODEL, "effort": EFFORT, "agentType": READER,
        "text": text,
    }
    stamp = _dt.datetime.now().strftime("%Y-%m-%d-%H%M%S")
    stem = re.sub(r"[^A-Za-z0-9._-]+", "-", label or document.stem).strip("-")[:60]
    run_dir = (runs or Path.cwd() / ".proofread-runs") / f"{stamp}-{stem}"
    run_dir.mkdir(parents=True, exist_ok=False)
    # LF only: a carriage return is a control character the Workflow tool's approval refuses.
    (run_dir / "workflow.js").write_text(render(data), encoding="utf-8", newline="\n")
    (run_dir / "text.txt").write_text(text, encoding="utf-8", newline="\n")
    meta = {k: v for k, v in data.items() if k != "text"}
    meta.update(words=len(text.split()), validated_up_to=LONGEST_VALIDATED, prepared=stamp, labels=labels)
    (run_dir / "run.json").write_text(json.dumps(meta, indent=1, ensure_ascii=False), encoding="utf-8")
    return run_dir


def main(argv: Optional[List[str]] = None) -> int:
    ap = argparse.ArgumentParser(description="Prepare a proofreading run.")
    ap.add_argument("document", nargs="?")
    ap.add_argument("--install", action="store_true",
                    help="install the reader and the skill for this machine's user, and stop")
    ap.add_argument("--runs", help="where to write the run (default: .proofread-runs in the working directory)")
    ap.add_argument("--label", help="a name for the run in place of the document's")
    a = ap.parse_args(argv)
    if a.install:
        for p in install():
            print(f"INSTALLED {p}")
        print("NEXT      start a new Claude Code session: it reads the reader when a session starts")
        return 0
    if not a.document:
        ap.error("give a document to proofread, or --install")
    run_dir = prepare(Path(a.document), Path(a.runs) if a.runs else None, a.label)
    meta = json.loads((run_dir / "run.json").read_text(encoding="utf-8"))
    print(f"RUN       {run_dir}")
    print(f"TEXT      {meta['words']} words, read whole"
          + (f" (longer than the longest validated, {LONGEST_VALIDATED:,})" if meta["words"] > LONGEST_VALIDATED
             else ""))
    print(f"NEXT      Workflow tool, scriptPath = {run_dir / 'workflow.js'}")
    print(f"THEN      python \"{HERE / 'collect.py'}\" \"{run_dir}\" --output \"<the output file the "
          f"Workflow notification names>\" --transcript \"<its transcript dir>\"")
    print("          (for a Word document on Windows with Word, collect.py also writes a copy with tracked changes)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
