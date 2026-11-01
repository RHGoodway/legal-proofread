---
name: proofread
description: Proofread a legal document in full and mark every error - typos, misspellings, wrong words, grammar, punctuation, defined terms, clause numbering, internal cross-references and inconsistencies - with code putting the whole text in front of the reader. Use for "proofread this", "check this agreement for errors", "/proofread".
---

# Proofread

**The rule.** A proofread is a read, so code puts the document's whole text into one reader's prompt. The reader never opens, searches or pages through the document, and the skill runs only through the Workflow tool, with no fallback. The reader is the agent type `legal-proofreader`, which can use no tool but its reply, on Opus at effort high.

## Once on each machine

    python "<this skill's folder>/scripts/prepare.py" --install

This copies the reader into `~/.claude/agents/` and the skill into `~/.claude/skills/proofread/`. Start a new session afterwards: Claude Code reads the reader when a session starts.

## Run it

    python "<this skill's folder>/scripts/prepare.py" "<document>"

Run the Workflow tool with the `scriptPath` it prints. When the notification arrives:

    python "<this skill's folder>/scripts/collect.py" "<run dir>" --output "<output file from the notification>" --transcript "<transcript dir from the notification>"

Give the user what it writes beside the run:

- `findings.md`: each mark with its place (line and clause), the words as written, what they should read, a note, and its source (the reader, or `code`: numbering, amounts in words against figures, weekdays against dates).
- For a Word document, on Windows with Word installed, `<document> - proofread.docx`: each fix a tracked change, each note or uncorrected mark a comment, all attributed to "Proofread". To make it again: `python "<this skill's folder>/scripts/word_marks.py" "<run dir>"`.

## What the report says

- **Read in full: NO.** The reader did not answer. Nothing was proofread; run it again.
- **Unplaced.** The reader quoted words that are not in the text. The mark is listed, never placed by guessing.
- **Not in the Word copy.** Word does not hold the mark's words as the text does, so the mark is in `findings.md` only.
- **Longer than the longest validated.** The document is past the length validated (38,223 words). It is still read whole by one reader.
- **The Word copy was not made**, with the reason. `findings.md` stands on its own.

## Refused

- `prepare.py` refuses a run when the reader is not installed, or differs from `agents/`.
- `prepare.py` reads only `.docx`, `.md` and `.txt`.
- `collect.py` refuses a result whose fingerprint is not the run's text.
- The Word copy refuses a document with tracked changes not yet decided.

Runs go to `.proofread-runs/` in the working directory; they carry the document's text, so keep that folder out of version control. The bench (`bench/score.py`) scores a run against a planted-error key.
