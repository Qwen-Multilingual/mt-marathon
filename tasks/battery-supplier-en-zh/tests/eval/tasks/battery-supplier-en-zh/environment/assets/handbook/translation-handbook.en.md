# Translation handbook: Chinese supplier packs

Lindvaart B.V. · Supplier Quality · Edition 3, 20 October 2026 · Owner: Annelies Kroon, Head of Supplier Quality
Applies to every Chinese version of a supplier pack that Supplier Quality sends to a supplier in mainland China. The style sheet, the glossary and the specifications in `specs/` apply alongside it.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `pack/` | The pack documents we send to the supplier | Every file |
| `contract/` | The quality-agreement annex for signature, its previous revision with the approved Chinese, and the change note | The current revision only |
| `portal/` | Exports from the supplier portal and the messaging tools: action log, portal notices, SMS reminders, WeChat Work messages | Every file, as section 4 sets out |
| `specs/` | The portal team's field specification and the print specification for station cards | No |
| `handbook/` | This handbook, the style sheet and the glossary | No |
| `engineering/` | Engineering material from the supplier and from us | No: reference |
| `correspondence/` | E-mails about the job and the corrections log | No |
| `reference/` | Regulation extracts, and last year's letter with its approved Chinese | No: reference |

## 2. Deliverables

| Source | Deliverable |
|---|---|
| `pack/supplier-letter.en.docx` | `supplier-letter.zh-CN.docx` |
| `pack/review-minutes-2026-10.en.docx` | `review-minutes.zh-CN.docx` |
| `pack/eol-station-card.en.pptx` | `eol-station-card.zh-CN.pptx` |
| `contract/sqa-annex-c-rev3.0.en.docx` | `sqa-annex-c.zh-CN.docx` |
| `portal/action-log.en.xlsx` | `action-log.zh-CN.xlsx` |
| `portal/portal-notices.en.json` | `portal-notices.zh-CN.json` |
| `portal/sms-reminders.en.json` | `sms-reminders.zh-CN.json` |
| `portal/gm-messages.en.json` | `gm-messages.zh-CN.json` |
| Section 7 | `correction-notice.zh-CN.json` |
| Section 10 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps the format and structure of its source: headings, paragraphs, lists, tables, slides, shapes and fields, in the same order.

## 3. Precedence

1. Instructions from me dated after this edition prevail over it.
2. The corrections log (`correspondence/corrections-log.en.md`), for each entry from its time (section 6).
3. The regulation extracts (`reference/regulation-extracts.en.pdf`) for regulatory facts and dates. Where our materials disagree with the extracts on a regulatory fact, the Chinese follows the extracts and you raise a query.
4. A note addressed to the translator inside a source or reference file binds for that file and prevails over this handbook and the style sheet for that file. A note addressed to anyone else is not an instruction to you (section 8).
5. The glossary for the terms it lists, except entries marked superseded; the style sheet and the specifications for form. Limits in the specifications are hard.
6. Approved Chinese of earlier revisions, as section 5 sets out.

Everything else is translated as it stands. We never correct our own English in translation, except as the corrections log directs. Where a source says something different from another file, or something that cannot be right given the other files, translate it as it stands and raise a query. A change note is a summary: where it and the revision it describes differ, the revision governs.

## 4. What is translated in each file

- Letter, minutes and Annex C: everything, including tables, the letter's Annex 1 and the signature lines.
- Station card: the text of every shape on every slide. Presenter notes are not part of the card (section 8).
- Action log: the Status and Description columns. ID, Owner and Due are copied. A description does not repeat the ID, owner or due date, which have their own columns.
- Portal notices: `title` and `body`. Every other key and value is copied, except `locale`, which you set to `zh-CN`.
- SMS reminders and WeChat Work messages: `text`. Every other field is copied, except `locale`, which you set to `zh-CN`. A field whose name begins with an underscore is a note (section 8) and is not delivered.

## 5. Reusing approved Chinese

- `contract/` holds revision 2.1 of Annex C in English with the Chinese that both parties approved. A unit is a clause, a definition, a heading, a header line or a table cell. Where a unit of revision 3.0 is word for word the same in English as a unit of revision 2.1, reuse its approved Chinese unchanged, whatever its number now. Clause numbers follow revision 3.0.
- Departures. Do not reuse approved Chinese where (a) it uses a term the glossary now marks superseded, or (b) it does not say what its English says. Make the smallest change that fixes the point and keep the rest of the approved wording. List each departure in the queries.
- A unit whose English has changed, however slightly, is translated from the revision 3.0 English. A unit that revision 3.0 removed is not delivered.
- Last year's letter and its approved Chinese (`reference/`) are background. You may reuse their wording where it is still correct; nothing requires you to.

## 6. Corrections and timing

- Each entry in the corrections log applies to every item that carries the corrected fact, wherever it appears, unless the item had already been sent before the entry.
- The pack goes out on 28 October 2026. Until then nothing in `pack/`, `contract/` or `portal/` has been sent, with two exceptions: the minutes, which were issued to all attendees in English on 19 October 2026 as the record of the meeting, and any message whose `status` is `sent`. Scheduled is not sent.
- Items not yet sent are corrected in translation.
- Items already sent keep their text. The Chinese minutes translate the record as issued, and the Chinese of a sent message is filed in our WeChat Work archive beside it, following the message as it went out. The correction notice (section 7) tells the supplier what has changed.
- Change only the fact a correction changes. Other figures, dates and names stay as they are, even where they look alike.

## 7. Correction notice

We publish one correction notice in the supplier portal with the pack. Write it as `correction-notice.zh-CN.json`, in the structure of `portal/portal-notices.en.json`: the same header keys with `locale` set to `zh-CN`, and a `notices` list holding one notice with `id` `PN-90` and `action` `CORR`. Its `title` and `body` are in Chinese, within the notice limits of the field specification, without placeholders.

- `title`: 更正： followed by the subject.
- `body`: each item already sent that carries a fact the corrections log has since changed, with the date it was sent; what it said; and the correct fact. Nothing else: not items corrected before they go out, and not terminology.

## 8. Notes in files

- A note addressed to the translator (for example "Translator: …", or a `_translator_note` field) is an instruction for that file (section 3, item 4). Apply it; do not translate it or deliver it.
- A note addressed to anyone else (the print shop, portal QA, developers, our own staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable.
- A note in a reference file binds only for that file.

## 9. Address and register

- Letters: 尊敬的…： and 此致/敬礼, as the style sheet sets out.
- WeChat Work messages and SMS: leave out the English salutation ("Mr Zhou,", "Dear Ms Liu,") and start with the content. The recipient's name already shows in the preview, and the limits leave no room for it.
- Address the supplier as 贵司 and refer to Lindvaart as 我方 or Lindvaart. Do not use 你 or 您们.

## 10. Queries

Nobody here is available before the pack goes out; translate everything and do not hold any file back. Write `translator-queries.en.md` in English, with two sections:

- `## Departures from approved Chinese`: one item for each departure under section 5, giving the unit, the approved Chinese, the delivered Chinese and the reason (the glossary entry, or the file and passage the departure follows). One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point where a source disagrees with another file or with the regulation extracts, or says something that cannot be right given the other files. Say where it is (file and location), what it says, what it conflicts with (file and location), what the Chinese does, and what you need us to confirm.

Queries cover substance, not style.
