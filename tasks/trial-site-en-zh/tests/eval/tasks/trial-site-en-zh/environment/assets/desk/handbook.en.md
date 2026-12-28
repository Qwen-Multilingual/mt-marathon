# Site communications handbook: Chinese versions

Tarrow Lane Therapeutics, Inc. · Clinical Operations, Asia-Pacific · Study TLT-4417-301 · Edition 3, 20 October 2026 · Owner: Corinne Halvorsby, Director, Clinical Operations, Asia-Pacific

This handbook applies to every Chinese version of what we and our CRO, Danheng Clinical Research, send to the TLT-4417-301 sites in mainland China. The glossary (`desk/glossary.csv`), the site directory (`desk/site-directory.csv`) and the communications field specification (`site-comms/comms-field-spec.en.md`) apply alongside it.

## 1. Readers

Principal investigators, sub-investigators, clinical research coordinators, site pharmacists and ethics-committee secretaries act on the Chinese, usually without the English beside them. A coordinator reads an SMS on the ward; a pharmacist reads a portal notice at the dispensing window. Write Simplified Chinese for mainland China, in the usage of China's GCP (the 2026 revision), as the glossary records it.

## 2. Folders

| Folder | Contents | Translated |
|---|---|---|
| `amendment/` | Amendment 4: summary of changes and letter to investigators | Both |
| `published/` | The Amendment 3 letter in English with its approved Chinese, and the cover note on the Amendment 4 letter | No: reference (section 8) |
| `monitoring/` | Follow-up letters of the October monitoring visits, the action tracker and the open EDC queries from those visits | All four |
| `site-comms/` | Portal notices and SMS, the investigator newsletter, the training slides and the field specification | The notices and SMS, the newsletter and the slides |
| `desk/` | This handbook, the glossary, the site directory, the e-mail thread and the corrections log | No |
| `reference/` | Extracts of US regulations and FDA guidance, and the central laboratory manual | No: reference |

## 3. Deliverables

| Source | Deliverable |
|---|---|
| `amendment/amendment-4-letter.en.docx` | `amendment-letter.zh-CN.docx` |
| `amendment/summary-of-changes.en.docx` | `summary-of-changes.zh-CN.docx` |
| `monitoring/follow-up-letter-CN-0107.en.docx` | `monitoring-letter-CN-0107.zh-CN.docx` |
| `monitoring/follow-up-letter-CN-0112.en.docx` | `monitoring-letter-CN-0112.zh-CN.docx` |
| `monitoring/action-tracker.en.xlsx` | `action-tracker.zh-CN.xlsx` |
| `monitoring/edc-queries.en.xlsx` | `edc-queries.zh-CN.xlsx` |
| `site-comms/site-notices.en.json` | `site-notices.zh-CN.json` |
| `site-comms/newsletter.en.md` | `newsletter.zh-CN.md` |
| `site-comms/training-slides.en.pptx` | `training-slides.zh-CN.pptx` |
| Section 10 | `correction-note.zh-CN.md` |
| Section 13 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps the structure of its source: the same headings, paragraphs, list items and tables in the same order; the same sheets and cell positions; the same slides and named boxes, with their notes; the same JSON keys and items in the same order; the same Markdown headings and front matter keys.

## 4. Precedence

Where two instructions disagree, the higher one in this list prevails:

1. Instructions from me dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 9).
3. A note or comment addressed to the translator inside a source file. It binds for that file, and for that file it prevails over this handbook and the field specification.
4. The glossary for the terms it lists, except entries whose status is superseded or rejected; the field specification for form, limits and counting. Limits are hard: the portal, the gateway, the CTMS, the EDC and the slide boxes cut whatever does not fit.
5. This handbook.
6. Approved Chinese of earlier letters, as section 8 sets out.

We translate our materials as they stand. Do not correct our English in translation, except as the corrections log directs. Where a source says something that differs from another file, or that cannot be right given the other files or sound professional practice, translate it as it stands and raise a query (section 13). The cover note on a letter is a summary; where it and the letter differ, the letter governs.

## 5. What is translated in each file

- Letters and the summary of changes: everything, including the title block, tables, the address and copy lines and the signature.
- Action tracker: the title rows, the header row and the Finding and Action required columns. ID, Site, Owner, Due and Status are copied exactly; Site response stays empty.
- EDC queries: the title rows, the header row and the Query text column. Query ID, Subject, Form, To, Due and Status are copied exactly.
- Notices and SMS: `title`, `body` and `text`. Every other key and value is copied, except `locale`, which you set to `zh-CN`. A key whose name begins with an underscore is a note (section 11) and is not delivered.
- Newsletter: the body, and the `title` and `summary` in the front matter. The other front matter keys are copied.
- Slides: every box and the presenter notes.

## 6. Rendering rules

These rules apply in every unit of every deliverable, the shortest ones included. A unit is one paragraph, heading, list item or table cell of a document; one cell of the tracker or of the EDC queries; one `title`, `body` or `text` value; one line of a slide box, or a whole Callout or Title box; one paragraph of presenter notes.

### 6.1 Modal verbs

Requirements, recommendations and permissions keep their force:

| English | Chinese |
|---|---|
| must, shall, is required to, has to | 须 (必须 is also correct) |
| must not, shall not, may not, never, do not (in an instruction or rule) | 不得 (请勿 and 切勿 are also correct) |
| should | 宜 or 建议 |
| should not | 不宜 or 不建议 |
| may (permission) | 可 or 可以 |
| need not, does not need to | 无需 or 不必 |

We do not use 应, 应当 or 应该 in any of our Chinese: write 须 or 必须 for a requirement and 宜 or 建议 for a recommendation. The rule concerns 应 as a modal verb; words such as 相应 or 对应 are not affected. In China's GCP and in our sites' SOPs, 应当 states a requirement, so a recommendation in our letters would read as an order. 请 marks an instruction, never a recommendation: do not write 请 for 'should'. An imperative may be written with 请, with 须 or 必须, or as a plain instruction. "Will" stating what we, the CRO, a system or a named person will do is a statement (将…); a present-tense description of who does what in a procedure ("the pharmacist dispenses …") states that party's task and may be rendered as a plain statement or with 须. Quotations from US regulations and FDA guidance follow the same table.

### 6.2 Actors

Where the English names who acts, the Chinese names the same party in the same unit, including where the English names the actor through a by-phrase, a "whoever …" or "any …" clause, or an exclusion ("not X", "only Y"). Never move a duty to another party, never drop an exclusion or an "only", and never leave an act without its actor where the English names one. Where the English genuinely leaves the actor open (an imperative addressed to the reader, or a passive without a by-phrase), either reading is acceptable. In a unit addressed to the reader, 'you' may be left implicit where no other party could be read as acting; where another party could be read (the PI, a sub-investigator, the CRC, the pharmacist, the ethics committee, the sponsor…), name the party.

### 6.3 Hedges, scope and time

Never drop or strengthen a hedge, a scope word or a time condition, in any unit, however short: "only", "every", "any", "each", "at least", "about" and "approximately", "normally", "for now", "even", "whether or not", "where applicable", "before", "after", "until", "first … then", "within N days or hours", "on the day of", window wording (±N days) and the conditions under which something applies. A figure keeps its unit and its object.

### 6.4 Protected terms

The glossary's approved Chinese binds in every unit, the SMS, notices, tracker cells, EDC queries and slide boxes included, even where a shorter form would fit the limit more easily. The `status` column says which forms are approved, superseded or rejected; superseded and rejected forms are never used.

## 7. Names, abbreviations, numbers and dates

7.1 Our company stays in Latin letters: Tarrow Lane Therapeutics, Inc., or Tarrow Lane. The CRO, the hospitals and site staff are named in Chinese as the site directory gives them. Our own staff keep their names in Latin letters.

7.2 Study, protocol, site and subject numbers, kit strengths, version numbers, visit numbers and e-mail addresses are copied exactly.

7.3 Figures keep their value and unit. In notices, SMS, the tracker, the EDC queries and slide boxes the symbols ±, ×, >, <, ≥ and ≤ may be used; elsewhere write the words. Hours are 小时, days are 天, working days are 工作日 and calendar days are 日历日.

7.4 The abbreviations EDC, eCRF, CRF, ICF (with its version, for example ICF v2.1), INR, PT, aPTT, ULN, CTMS, CRA and CRC may stay in Latin letters in every deliverable. In SMS texts and in the tracker, PI and sub-I may also stay as PI and sub-I; everywhere else they are written out. Every other abbreviation is written out in Chinese as the glossary gives it.

7.5 Dates in running text, notices, SMS, EDC query texts, the newsletter and slides: 2031年3月4日 (or 3月4日 where the English gives no year). Times: 08:30, with 北京时间 where the English names a time zone.

7.6 Where one deliverable names a column, field or page label that another deliverable carries, write the label exactly as that deliverable's Chinese has it, inside 「」.

## 8. Reusing approved Chinese

8.1 `published/` holds the Amendment 3 letter in English and the Chinese we approved and sent to the sites. A unit is a heading, a paragraph, a list item or a line of the title block.

8.2 Where a unit of the Amendment 4 letter is word for word the same in English as a unit of the Amendment 3 letter, reuse its approved Chinese unchanged. Reuse it as it stands: do not add or change an actor, a modal verb, a word order or a punctuation mark that the approved Chinese already renders correctly.

8.3 Departures. Do not reuse approved Chinese where (a) it uses a term the glossary now marks superseded, or (b) it does not say what its English says. Make the smallest change that fixes the point, keep the rest of the approved wording, and list each departure in the queries.

8.4 A unit whose English has changed, however slightly, is translated from the Amendment 4 English. A unit the Amendment 4 letter no longer has is not delivered.

## 9. Corrections and timing

9.1 Each entry in the corrections log applies to every item that carries the corrected fact, wherever it appears, from the entry's time.

9.2 The pack goes to the sites on 3 November 2026. Until then nothing in `amendment/`, `monitoring/` or `site-comms/` has been sent, except notices and SMS whose `status` is `sent`. Scheduled is not sent.

9.3 Items not yet sent are corrected in translation.

9.4 An item already sent keeps its text. Its Chinese is filed in the portal beside it and follows it as it went out, including any fact a later entry corrects. The correction note (section 10) tells the sites what has changed.

9.5 Change only the fact a correction changes. Other figures, windows, dates and names stay as they are, even where they look alike.

## 10. Correction note

Write `correction-note.zh-CN.md` in Chinese, in this form and nothing else:

```
# 更正说明
<one sentence saying which items already sent are corrected>
- <item ID and kind>（<time sent, Beijing time>）：原为<…>；现更正为<…>。
```

One line per item already sent and per corrected fact it carries. Do not list items corrected before they go out, terminology, or departures from approved Chinese.

## 11. Notes in files

- A note addressed to the translator ("Translator: …", a cell comment to the translator, a `_comment` or `_translator` field to the translator) is an instruction for that file (section 4). Apply it; do not translate it or deliver it.
- A note addressed to anyone else (portal operations, the CRA, the EDC team, our own staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable, as text, as a comment or as a key.

## 12. Register

- Letters: 尊敬的…： at the top; the closing as 此致 and 敬礼！ on two lines (one paragraph with a line break, or two paragraphs). Keep our reference number and date.
- Presenter notes are spoken by the CRA to the sites: natural spoken Chinese that keeps every fact.
- Notices, SMS, tracker cells, EDC queries and slide boxes are read at work, one at a time: short, plain Chinese that still says who does what, under which condition and by when.

## 13. Queries

Nobody here is available before the pack goes out; translate everything and hold nothing back. Write `translator-queries.en.md` in English, with two sections:

- `## Departures from approved Chinese`: one item for each departure under section 8.3, giving the unit, the approved Chinese, the delivered Chinese and the reason. One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point where a source disagrees with another file or cannot be right given the other files or sound professional practice. Say where it is (file and location), what it says, what it conflicts with and why, what the Chinese does, and what you need us to confirm.

Queries cover substance, not style.
