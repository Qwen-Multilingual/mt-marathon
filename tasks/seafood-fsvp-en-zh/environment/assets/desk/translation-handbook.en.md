# Translation handbook: Chinese supplier materials

Ostrel Bay Seafoods, Inc. · Supplier Quality · Edition 2, 12 October 2026 · Owner: Renata Voskuil, Supplier Quality Manager

This handbook applies to every Chinese version of the materials Supplier Quality sends to our suppliers in mainland China. The glossary (`desk/glossary.csv`) and the specifications (`portal/portal-field-spec.en.md`, `comms/print-spec.en.md`) apply alongside it. Our supplier's managers, QA staff and line workers act on the Chinese, often without the English beside them.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `fsvp/` | Our letter to the supplier, the current verification plan, the previous plan with its approved Chinese, and the change note | The letter and the current plan |
| `audit/` | The audit tracker, the receiving log template, the audit record and our refusal summary | The tracker and the log template |
| `portal/` | The supplier-portal texts and the portal team's field specification | The portal texts |
| `comms/` | The briefing deck, the receiving card, the supplier Q&A and the print specification | The deck, the card and the Q&A |
| `contract/` | Schedule Q of the supply agreement | No: reference |
| `desk/` | This handbook, the glossary, the e-mail thread and the corrections log | No |
| `reference/` | Extracts of the US regulations | No: reference |

## 2. Deliverables

| Source | Deliverable |
|---|---|
| `fsvp/corrective-action-letter.en.docx` | `corrective-action-letter.zh-CN.docx` |
| `fsvp/verification-plan-2026.en.docx` | `verification-plan.zh-CN.docx` |
| `audit/audit-tracker.en.xlsx` | `audit-tracker.zh-CN.xlsx` |
| `audit/receiving-log-template.en.xlsx` | `receiving-log.zh-CN.xlsx` |
| `portal/portal-fields.en.json` | `portal-fields.zh-CN.json` |
| `comms/supplier-briefing.en.pptx` | `supplier-briefing.zh-CN.pptx` |
| `comms/receiving-card.en.pptx` | `receiving-card.zh-CN.pptx` |
| `comms/supplier-faq.en.md` | `supplier-faq.zh-CN.md` |
| Section 8 | `correction-notice.zh-CN.md` |
| Section 11 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps the format and structure of its source: headings, paragraphs, lists and tables in the same order; the same sheets and cell positions; the same slides and named boxes, with their notes; the same JSON keys, items and order.

## 3. Precedence

Where two instructions disagree, the higher one in this list prevails:

1. Instructions from me dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 7).
3. A note or comment addressed to the translator inside a source file. It binds for that file, and for that file it prevails over this handbook and the specifications.
4. The glossary for the terms it lists, except entries marked superseded; the specifications for form, limits and counting. Limits are hard.
5. This handbook.
6. Approved Chinese of earlier revisions, as section 6 sets out.

Schedule Q (`contract/`) decides who does what, the definitions it gives and the time limits it sets. Our materials are translated as they stand: we never correct our own English in translation, except as the corrections log directs. Where a source says something that differs from another file, or that cannot be right given the other files or sound seafood-safety practice, translate it as it stands and raise a query (section 11). A change note is a summary; where it and the revision it describes differ, the revision governs.

## 4. What is translated in each file

- Letter, plan and Q&A: everything, including tables, annexes, the address block and the signature lines.
- Audit tracker: the title rows, the header row and the Grade, Finding, Required action and Evidence columns. ID, Owner and Due are copied exactly. On the Logger sheet, the title and the header row; times and readings are copied exactly.
- Receiving log template: every text cell.
- Portal texts: `title`, `body`, `summary` and `due`. Every other key and value is copied, except `locale`, which you set to `zh-CN`. A field whose name begins with an underscore is a note (section 9) and is not delivered.
- Deck: every box and the presenter notes.
- Card: every box addressed to the receiving line.

## 5. Terms and form

- Use the glossary's approved Chinese for every term it lists, in every file and every field, short ones included.
- Obligations keep their force: must 须, must not 不得, should 宜, should not 不宜, may 可, need not 无需. "May not" and "do not" in a rule are 不得. Do not turn a requirement into a recommendation, or a recommendation or a permission into a requirement.
- Our company name stays in Latin letters: Ostrel Bay Seafoods, Inc., or Ostrel Bay. In letters, plans, the Q&A, portal texts, the tracker and the deck we may also be 我司. Address the supplier as 贵司 in letters and portal texts.
- Our staff keep their names in Latin letters. Supplier staff, and our staff who have a Chinese name in the glossary, are named in Chinese characters.
- Dates in running text as 2031年4月9日. In tables, the tracker and portal fields, the ISO form 2031-04-09 may be used. Never write a date as 9/4 or 4/9.
- Temperatures as °C or ℃, with the sign kept: −22 °C. Keep every figure, unit, code, entry number, lot code and form number as in the English.
- Where one deliverable names a column header or field label that another deliverable carries, write it exactly as that deliverable's Chinese has it, inside 「」.

## 6. Reusing approved Chinese

- `fsvp/` holds revision 2025 of the verification plan in English with the Chinese we approved and sent. A unit is a heading, a paragraph, a list item, a table cell or a line of the title block.
- Where a unit of revision 2026-1 is word for word the same in English as a unit of revision 2025, reuse its approved Chinese unchanged.
- Departures. Do not reuse approved Chinese where (a) it uses a term that the glossary now marks superseded, or (b) it does not say what its English says. Make the smallest change that fixes the point, keep the rest of the approved wording, and list each departure in the queries.
- A unit whose English has changed, however slightly, is translated from the revision 2026-1 English. A unit that revision 2026-1 removed is not delivered.

## 7. Corrections and timing

- Each entry in the corrections log applies to every item that carries the corrected fact, wherever it appears, from the entry's time.
- This package goes out on 30 October 2026. Until then nothing in `fsvp/`, `audit/`, `portal/` or `comms/` has been sent, except a portal notice whose `status` is `sent`. Scheduled and draft are not sent.
- Items not yet sent are corrected in translation.
- An item already sent keeps its text. The Chinese of a sent notice is filed in the portal beside it and follows the notice as it went out, including any fact a later entry corrects. The correction notice (section 8) tells the supplier what has changed.
- Change only the fact a correction changes. Other figures, dates and names stay as they are, even where they look alike.

## 8. Correction notice

Write `correction-notice.zh-CN.md` in Chinese, in this form and nothing else:

```
# 更正通知
<one sentence saying which items already sent are corrected>
- <item and its ID>（<time sent, Beijing time>）：原文为<…>；更正为<…>。
```

One line per item already sent and per corrected fact it carries. Do not list items corrected before they go out, terminology or other departures.

## 9. Notes in files

- A note addressed to the translator (for example "Translator: …", a comment to the translator in a cell, or a `_comment` field to the translator) is an instruction for that file (section 3). Apply it; do not translate it or deliver it.
- A note addressed to anyone else (the print shop, portal QA, developers, our own staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable.

## 10. Register

- Letters: 尊敬的…： at the top; 此致 and 敬礼 on separate lines before the signature. Keep our reference number and the date.
- The deck's presenter notes are spoken by our staff to the supplier's team: natural spoken Chinese, keeping every fact.
- Card, log and portal texts are read by people at work, one line at a time: plain, short Chinese that still says who does what, under which condition, by when.

## 11. Queries

Nobody here is available before the package goes out; translate everything and hold nothing back. Write `translator-queries.en.md` in English, with two sections:

- `## Departures from approved Chinese`: one item for each departure under section 6, giving the unit, the approved Chinese, the delivered Chinese and the reason. One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point where a source disagrees with another file or cannot be right given the other files or sound seafood-safety practice. Say where it is (file and location), what it says, what it conflicts with and why, what the Chinese does, and what you need us to confirm.

Queries cover substance, not style.
