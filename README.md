# Legal proofread

A Claude Code skill that proofreads a legal document in full and marks every error it finds: typos, misspellings, wrong words, grammar, punctuation, defined terms, clause numbering, internal cross-references, and anything stated two inconsistent ways. For a Word document it also makes a copy with each fix as a tracked change and each note as a comment, ready to accept or reject.

## How it works

Claude proofreads well once it has actually read the text. The failures are in getting the text to it: a search in place of a read, or a read that stops after the first chunk a file tool returns. So this skill never asks Claude to open the document.

1. **Code reads the document.** `prepare.py` takes the operative text of the document (tracked changes accepted, struck text out, Word's automatic clause numbers put back in front of each paragraph, spacing exactly as written) and writes it, whole, into a Workflow script.
2. **One reader, with no tools.** The script gives the whole text to one reader in its prompt. The reader is an agent type, `legal-proofreader`, that can do nothing but return its marks: it cannot open a file, search, fetch a page or reach a connected service. That also keeps its context small: about 11,000 tokens in all for a 3,800-word document, where a reader carrying the session's tools and services started at about 70,000.
3. **Code places every mark.** `collect.py` checks the result was made on this run's text, finds each quoted span in the text, and lists any mark whose words are not there rather than placing it by guesswork. Three deterministic checks run beside the reader: clause numbering, amounts in words against figures, and weekdays against dates.
4. **Word does the tracked changes.** `word_marks.py` makes the fixes in one copy of the document and has Word compare it with the original, so the tracked changes and comments are attributed to "Proofread" and the original is never touched.

## How well it works

It was tested on fictional English-law documents with planted errors, built by an agent that never saw the skill, and scored by code (`bench/score.py`).

| Document | Words | Planted errors | Caught |
| --- | --- | --- | --- |
| Letter of claim | 2,980 | 27 | 27 |
| Witness statement | 3,842 | 27 | 27 |
| Advice memo | 3,767 | 27 | 27 |
| Supply agreement | 4,947 | 29 | 29 |
| Shareholders' agreement | 15,061 | 45 | 45 |
| Share purchase agreement, automatic numbering and tables | 38,223 | 75 | 74 |

The first five rows are one run each of this copy; every mark was also placed in the Word copy. The witness statement caught all 27 in each of five further runs. There were no false marks: the few extra marks were the other half of a planted inconsistency, or real slips in the base text. A short document takes about a minute and costs about $0.11 to $0.15 at API list prices; the 15,061-word agreement cost $0.32, and the 38,223-word one $0.66 in under two minutes. In comparison runs, Opus at effort medium missed a little more, extra-high effort caught no more at nearly twice the cost, and Sonnet missed more at both efforts and was slower.

## What you need

- [Claude Code](https://code.claude.com) with the Workflow tool, which is available on paid plans and with API access (on Pro, turn on "Dynamic workflows" in `/config`), and access to Opus.
- Python 3.10 or later. No packages are needed to proofread.
- For the Word copy with tracked changes: Windows, Microsoft Word, and `pip install pywin32`. Without them you still get `findings.md`.

## Install

```
git clone https://github.com/RHGoodway/legal-proofread
python legal-proofread/proofread/scripts/prepare.py --install
```

This copies the reader into `~/.claude/agents/` and the skill into `~/.claude/skills/proofread/`. Start a new Claude Code session afterwards, since Claude Code reads agent definitions when a session starts.

## Use

In Claude Code, ask it to proofread a document ("proofread contract.docx"). The skill runs `prepare.py`, the Workflow, then `collect.py`, and hands you `findings.md` and, for a Word document, the marked copy. Runs are written to `.proofread-runs/` in the working directory; they carry the document's text, so keep that folder out of version control.

The reader is told it is proofreading a legal document for an English law firm, with British English as the standard. It does not mark matters of style or preference, and it leaves quoted case law and statute as quoted.

## Scoring your own test set

`bench/score.py` scores a collected run against a key of planted errors; its docstring gives the key's format. Keep the key away from the skill and never tune the skill from it, or the score measures the tuning.

## Licence

MIT. See `LICENSE`.
