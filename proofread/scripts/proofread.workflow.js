export const meta = {
  name: 'proofread',
  description: 'Proofread a legal document: one reader is given the whole text in its prompt; code checks it was answered',
  whenToUse: 'Run only from a script prepare.py has written; it carries the document text.',
  phases: [{ title: 'Read', detail: 'one reader; the whole text is in its prompt' }],
}

// The template for proofreading. prepare.py replaces the next line with the run's data: the
// document's operative text, the reader, and the model and effort. Nothing here fetches the
// document: the text reaches the reader in its prompt. The reader's marks come back as given;
// collect.py places them in the text.
const DATA = /*@DATA@*/null

if (!DATA || typeof DATA.text !== 'string') throw new Error('proofread: run this only from a script prepare.py wrote')
// The reader is the agent type with no tool but its structured reply, never the Workflow's own.
if (!DATA.agentType) throw new Error('proofread: the script names no reader; prepare it again')
const TEXT = DATA.text

const KINDS = 'typos; misspellings; wrong words (a real word in the wrong place, such as "form" for "from", ' +
  '"trail" for "trial", or a party named in the wrong role); grammar (including agreement of subject and verb, ' +
  'singular and plural, tense, "fewer" and "less", "a" and "an"); punctuation; defined terms (used but not ' +
  'defined, defined twice, used in a different form or case, written in lower case where the defined term is ' +
  'meant, misspelt, used before they are defined, defined but never used, or out of alphabetical order where the ' +
  'definitions are listed alphabetically); clause and paragraph numbering (missing, duplicated, out of order); ' +
  'internal cross-references (to a clause, paragraph or schedule that does not exist, or to the wrong one); the ' +
  'document departing from its own conventions (a date, amount, currency, percentage or quotation mark written ' +
  'differently from the rest, a heading in a different case from the others, a word spelt or hyphenated two ' +
  'ways); and anything stated two inconsistent ways (names, dates, amounts in words and figures, weekdays and ' +
  'dates, totals, a summary that contradicts the body)'
const CATEGORIES = ['typo', 'misspelling', 'wrong-word', 'grammar', 'punctuation', 'definition', 'numbering',
  'cross-reference', 'consistency', 'other']

// A departure from the document's own convention is an error; the convention it chose is not. The note
// says where the convention is set, so a mark can be rejected at a glance where the mix is meant.
const STANDARD = 'British English is the house standard. Where the document departs from a convention it ' +
  'follows elsewhere, mark the departure, and say in the note where the convention is set; which convention the ' +
  'document chose is not an error. Otherwise do not mark matters of style or preference, and do not rewrite ' +
  'anything that is correct. Quoted case law and statute stay as quoted.'

const LIST_RULES = 'Return every error you find. For each: quote: the words exactly as they appear in the text, ' +
  'enough of them (usually 3 to 10) that they occur only once in it; fix: the same words corrected, or an empty ' +
  'string where the fix needs the author; category: one of ' + CATEGORIES.join(', ') + '; note: one short ' +
  'sentence where the fix is not self-explanatory (for an inconsistency, say where the other version is). If you ' +
  'find nothing, return an empty list.'

// The reader is shown each tab and other control character (bar the line feed) as a space. A
// reader that copies a raw tab into a quote ("19.6<tab>by clause") sends JSON that cannot be
// parsed and must be asked again; 4 of 29 readers did so. Every word still reaches the reader,
// collect.py checks the fingerprint of the text itself, and its matching treats any run of
// whitespace as one space, so marks are placed as before.
function shown(s) {
  return s.split('').map(c => (c.charCodeAt(0) < 32 && c !== '\n') ? ' ' : c).join('')
}

// The whole document, however long, goes to one reader: splitting it lost what straddled the cut.
const PROMPT = 'You are proofreading a legal document for an English law firm. Its text is below, between ' +
  'the markers. It is the whole document. Use no tools: everything you need is in this message. Read every ' +
  `line of the text.\n\nMark every error of these kinds: ${KINDS}. ${STANDARD}\n\n${LIST_RULES}` +
  `\n\n<<<TEXT\n${shown(TEXT)}\nTEXT>>>`

const MARKS = {
  type: 'object',
  properties: {
    marks: {
      type: 'array',
      items: {
        type: 'object',
        properties: {
          quote: { type: 'string' }, fix: { type: 'string' },
          category: { type: 'string', enum: CATEGORIES }, note: { type: 'string' },
        },
        required: ['quote', 'fix', 'category'],
      },
    },
  },
  required: ['marks'],
}

phase('Read')
const reply = await agent(PROMPT, { label: 'read', phase: 'Read', schema: MARKS,
  model: DATA.model, effort: DATA.effort, agentType: DATA.agentType })
if (!reply) log('NOT COMPLETE: the reader did not answer')

// The reader's marks as given, or null where it did not answer.
return {
  document: DATA.document, sha256: DATA.sha256, model: DATA.model, effort: DATA.effort,
  marks: reply ? reply.marks || [] : null,
}
