# Legal proofread

A Claude Code skill that proofreads a legal document in Word from beginning to end and marks every error it finds. It returns a copy of the document with each fix as a tracked change and each query as a comment, for you to accept or reject. It also reads Markdown and plain text; a Google Docs or Pages document can be downloaded as a Word file first.

It looks for:

- typos, misspellings and wrong words ("trail" for "trial", a missing "not", a party named in the wrong role);
- grammar and punctuation;
- defined terms used before they are defined, never defined, defined twice, written in lower case, or defined and never used;
- clause numbering and internal cross-references;
- anything stated two ways: names, dates, amounts in words and figures, weekdays against dates, totals;
- inconsistent style: one date, amount or heading written differently from all the others;
- in a Word document, formatting that differs from the rest, such as a definition not in bold or a paragraph pasted in another font.

## How it works

Claude proofreads well when the whole text is in front of it. The skill puts it there, and leaves everything else to code.

1. **Code reads the document.** `prepare.py` takes the text as a reader of the document would see it: tracked changes accepted, struck text left out, Word's automatic clause numbers restored. It writes the whole text into a Workflow script.
2. **One reader, with no tools.** The script gives the whole text to one reader, the agent type `legal-proofreader`, in its prompt. It runs on Opus and can do nothing but return its marks: it cannot open a file, search, browse or reach a connected service.
3. **Code places every mark.** `collect.py` checks the marks were made on this text and finds each quoted passage in it. A mark whose words it cannot find is listed, never placed by guesswork. It also checks numbering, amounts in words against figures, weekdays against dates and, in a Word document, formatting.
4. **Word makes the tracked changes.** `word_marks.py` makes the fixes in a copy and has Word compare it with the original. Every change and comment is attributed to "Proofread", and the original is not touched.

**How well it works.** It was tested on a fictional 17,000-word shareholders' agreement with planted errors, built by an agent that never saw the skill and scored against a sealed answer key. Over 20 runs it caught 99% of 60 errors planted at a realistic density, and 95% of 200 in a stress copy, with about one false mark in twenty documents.

## What you need

- [Claude Code](https://code.claude.com) with the Workflow tool, which is available on paid plans and with API access (on Pro, turn on "Dynamic workflows" in `/config`), and access to Opus.
- Python 3.10 or later. No packages are needed to proofread.
- For the Word copy with tracked changes: Windows, Microsoft Word, and `pip install pywin32`. Without them you still get `findings.md`.

## Install

```
git clone https://github.com/RHGoodway/legal-proofread
python legal-proofread/proofread/scripts/prepare.py --install
```

This copies the reader into `~/.claude/agents/` and the skill into `~/.claude/skills/proofread/`. Start a new Claude Code session afterwards: Claude Code reads agent definitions when a session starts.

## Use

Ask Claude Code to proofread a document ("proofread contract.docx"). The skill runs `prepare.py`, the Workflow, then `collect.py`, and gives you `findings.md` and, for a Word document, the marked copy. Runs are written to `.proofread-runs/` in the working directory. They carry the document's text, so keep that folder out of version control.

The reader works to British English and English legal drafting, and leaves quoted case law and statute as quoted. It does not impose a house style. If a document writes dates as "1 January 2026" throughout and once as "January 1, 2026", it marks the odd one out; it does not tell you which style to use.

A long document is read whole by one reader. A 40-page agreement takes about three minutes and costs about $0.70 at API list prices.

## Testing it on your own documents

`bench/score.py` scores a collected run against a key of planted errors; its docstring gives the key's format. Keep the key away from the skill and never tune the skill from it, or the score measures the tuning. The skill's own tests run with `python -m pytest tests` and need `pytest` and `python-docx`.

## Licence

MIT. See `LICENSE`.
