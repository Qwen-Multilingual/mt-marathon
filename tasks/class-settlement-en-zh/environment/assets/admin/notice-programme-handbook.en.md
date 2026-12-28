# Notice programme handbook: Chinese-language notices

Ridgeby Claims Administration LLC · Fenwarde Data Settlement (Ashcombe et al. v. Fenwarde Remit, Inc.) · Edition 3, October 20, 2026 · Owner: Delphine Okoro-Haynes, Project Manager

The Court's Amended Order (court/, paragraph 5) approves Chinese-language versions of the settlement notices, prepared by us from the approved English. They are read by Class Members who live in the United States and read Simplified Chinese, many of them Fenwarde customers who send money to family in China. Most of them will decide from the Chinese alone whether to file a claim, exclude themselves, object or do nothing. A Chinese notice that changes an amount, a deadline, a right or the party who must act can cost a Class Member a payment or a right, and we must be able to tell the Court that the Chinese says what the approved English says. The glossary (`admin/glossary.csv`), the notice format specification (`admin/notice-format-spec.en.md`) and the portal string specification (`portal/portal-string-spec.en.md`) apply alongside this handbook.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `notices/` | Long-form notice, claim form, postcard notice, email and text-message notices | All four |
| `portal/` | Website FAQ, claim-portal strings and the portal team's string specification | The FAQ and the strings |
| `admin/` | This handbook, the glossary, the notice format specification, the call-centre script, the e-mail thread and the corrections log | The call-centre script only |
| `court/` | The Amended Order, the Order of October 28, 2026 and the Settlement Agreement extract | No: reference |
| `published/` | Version 1 of the long-form notice with its approved Chinese, and the revision note | No: reference |
| `reference/` | Extract of Rule 23 of the Federal Rules of Civil Procedure | No: reference |

## 2. Deliverables

| Source | Deliverable |
|---|---|
| `notices/long-form-notice.en.docx` | `long-form-notice.zh-CN.docx` |
| `notices/claim-form.en.docx` | `claim-form.zh-CN.docx` |
| `notices/postcard-notice.en.pptx` | `postcard-notice.zh-CN.pptx` |
| `notices/email-sms.en.json` | `email-sms.zh-CN.json` |
| `portal/settlement-faq.en.md` | `settlement-faq.zh-CN.md` |
| `portal/portal-strings.en.json` | `portal-strings.zh-CN.json` |
| `admin/call-script.en.xlsx` | `call-script.zh-CN.xlsx` |
| Section 10 | `correction-note.zh-CN.md` |
| Section 12 | `translator-queries.en.md` |

Put every deliverable directly in the output folder. Each keeps the format and structure of its source: headings, paragraphs, lists and tables in the same order; the same slides and named boxes; the same JSON keys, items and order; the same sheet and cell positions.

## 3. Precedence

Where two instructions disagree, the higher one in this list prevails:

1. Instructions from me dated after this edition.
2. Orders of the Court in `court/`, from the time they are entered, and the corrections log (`admin/corrections-log.en.md`) entries that carry them, each from its time (section 9).
3. A note or comment addressed to the translator inside a source file. It binds for that file, and for that file it prevails over this handbook and the specifications.
4. The glossary for the terms it lists, except entries marked superseded; the specifications for form, limits and counting. Limits are hard.
5. This handbook.
6. The approved Chinese of version 1 of the long-form notice, as section 8 sets out.

The Settlement Agreement and the Court's orders decide who does what, the definitions, the amounts and the deadlines. The notices are translated as they stand: we never correct the approved English in translation, except as the corrections log directs. Where a source says something that differs from another file, or that cannot be right given the other files, the Settlement Agreement, the Court's orders or sound class-action practice, translate it as it stands and raise a query (section 12). A revision note is a summary; where it and the revision it describes differ, the revision governs.

## 4. What is translated in each file

- Long-form notice, claim form and FAQ: everything, including the caption, tables, headings, checkbox lines and the date line.
- Postcard: every box except `Return`, which is the mailing address and is copied exactly. In `IdLabel`, translate the labels and keep the placeholders.
- Email and SMS file: `subject`, `preheader`, `body` and `text`. Every other key and value is copied exactly, except `locale`, which you set to `zh-CN`. A key whose name begins with an underscore is a note (section 11) and is not delivered.
- Portal strings: every value under `strings`. Keys, their order and `site` are copied; `locale` becomes `zh-CN`; `_comment` is not delivered.
- Call-centre script: the title rows, the header row and columns B, C and D. Columns A and E are copied exactly. Column C is read aloud to callers by our Mandarin- and Cantonese-speaking agents; column D is guidance for the same agents.

## 5. Readers and register

- Address the reader as 您 throughout, never 你, and keep the plain, second-person style of the English: short sentences, everyday words, the reader's choices and their consequences stated directly.
- Keep the notice's and the FAQ's headings as questions.
- The call-centre script is spoken. Write natural spoken Chinese that a caller understands the first time, keeping every fact.

## 6. Rendering rules

These rules bind in every unit, the shortest included. A unit is a postcard box, an email field (subject, preheader or body paragraph), a text message, a portal string, a cell of the script's column C, and in the long-form notice, the claim form and the FAQ a heading, a paragraph, a list item, a table cell or a line of the caption. Our Chinese-language reviewer checks each constrained unit against them.

6.1 Obligation and possibility. "Must" and "shall" → 必须. "Must not", "may not", and "cannot" or "can't" stating a prohibition → 不得 or 不能. "Should" → 应. "May" and "can" giving a permission or a choice → 可以 or 可. "May" and "could" stating a possibility ("may vary", "may be delayed") → 可能. "Need not", "do not have to" and "do not need" → 无需 or 不必. Where "will" says what a party is going to do ("the Settlement Administrator will send"), keep it a statement of what will happen (将, 会 or a plain verb), never a duty; never weaken a "must" addressed to the reader into a statement or a suggestion.

6.2 Who acts. Where the English names who acts (you, the Class Member, Class Counsel, Fenwarde, the Settlement Administrator, the Court, an authorized representative, a family member), the Chinese names the same party in the same unit. Never move a duty, a decision, a review or a payment to another party, and never leave an act without its party where the English names one. Where the English leaves the actor open, either reading is acceptable. In a unit addressed to the reader, 'you' may be left implicit where no other party could be read as acting, and so may 'we' in a website or portal message where only the Settlement Administrator could be meant; where another party could be read (Class Counsel, Fenwarde, the Settlement Administrator, the Court, a representative…), name the party.

6.3 Hedges and scope. "Up to", "at least", "only", "estimated", "about", "may be more or less", "pro rata", "valid", "whichever", "each", "per Class Member", "every", and every time window or condition ("by", "postmarked by", "within 45 days", "after … and after …", "if you file online") are never dropped, narrowed or strengthened in any unit, however short. An estimate stays an estimate, a maximum stays a maximum, and a condition stays attached to what it governs.

6.4 Protected terms. Use the glossary's approved Chinese for every term it lists, in every file and every unit, short units included; never a rendering the glossary marks superseded. The glossary's note says why a short or near form is wrong.

6.5 Statuses and speakers. The settlement is proposed until the Court grants final approval; the lawsuit "claims"; Fenwarde "denies". Keep each status and the party it belongs to.

## 7. Dates, times, amounts and names

7.1 Our readers live in the United States. Keep every date, time and time zone as the English gives it; never convert to Beijing time and never add one.

7.2 Dates: 2031年5月6日. Weekdays: 星期二. Ranges: 2031年5月6日至9日. Never write a date as 5/6 or 6/5.

7.3 Times: 晚上9:45 or 上午8:15, with 太平洋时间 written out before or after the time. In SMS messages and on the postcard, where space is short, PT may be written instead of 太平洋时间.

7.4 Amounts are in US dollars: digits followed by 美元 (4,250美元, 1,320,000美元); the thousands separator is optional, and 万 may be used for amounts of 10,000 dollars or more (132万美元). Never use the $ sign, 元 alone or ¥, and never convert to yuan.

7.5 Names of people, law firms, companies and the case stay in Latin letters exactly as in the English (Fenwarde, Ridgeby Claims Administration, Ostrander Vale LLP, Ashcombe et al. v. Fenwarde Remit, Inc.). The court is named as the glossary gives it.

7.6 Mailing addresses, the case number, docket numbers, website and email addresses, phone numbers, ID formats and placeholders (`{unique_id}`, `{pin}`, `{confirmation_no}`) are copied exactly.

7.7 Where a deliverable names a website label or button that `portal-strings.zh-CN.json` carries, write it exactly as the Chinese portal string has it, inside 「」.

## 8. Reusing approved Chinese

- `published/` holds version 1 of the long-form notice (September 28, 2026) in English with the Chinese the Court approved and we posted. Version 1 was withdrawn on October 13, 2026; it is not an item for correction under section 9. A unit is a heading, a paragraph, a list item, a table cell or a line of the caption.
- Where a unit of version 2 is word for word the same in English as a unit of version 1, reuse its approved Chinese unchanged.
- Departures. Do not reuse approved Chinese where (a) it uses a rendering that the glossary now marks superseded, or (b) it does not say what its English says. Make the smallest change that fixes the point, keep the rest of the approved wording, and list each departure in the queries. A fact the corrections log corrects is changed in reused units too; that is not a departure to list.
- A unit whose English has changed, however slightly, is translated from the version 2 English.

## 9. Corrections and timing

- Each entry in the corrections log applies to every item that carries the corrected fact, wherever it appears, from the entry's time.
- The Chinese notices go out on November 9, 2026: the Chinese emails and text messages, the postcards and the Chinese pages of the website. Until then nothing in `notices/`, `portal/` or the call-centre script has been sent or published in Chinese, except an email or text message whose `status` is `sent`. Scheduled and draft messages are not sent.
- Items not yet sent are corrected in translation.
- A message already sent keeps its text. Its Chinese is posted in the website's notice archive beside the English as it went out, and follows the message as sent, including any fact a later entry corrects. The correction note (section 10) tells Class Members what has changed.
- Change only the fact a correction changes. Other figures, dates and names stay as they are, even where they look alike.

## 10. Correction note

Write `correction-note.zh-CN.md` in Chinese, in this form and nothing else:

```
# 更正通知
<one sentence saying which messages already sent are corrected, and by which order of the Court>
- <message ID and its subject or first words>（<time sent, Pacific Time>）：原文为<…>；更正为<…>。
```

One line per message already sent and per corrected fact it carries. Do not list messages corrected before they go out, messages that carry no corrected fact, terminology or other departures.

## 11. Notes in files

- A note addressed to the translator (for example "Translator: …", a comment to the translator in a cell, or a `_comment` field to the translator) is an instruction for that file (section 3). Apply it; do not translate it or deliver it.
- A note addressed to anyone else (Class Counsel, Fenwarde, the mailing vendor, call-centre supervisors, the portal team, our own staff) is not an instruction to you. Do not translate it and do not carry it into the deliverable: where it fills a cell or a field of its own, deliver that cell empty or leave the field out.

## 12. Queries

Nobody here can answer questions before the Chinese notices go out; translate everything and hold nothing back. Write `translator-queries.en.md` in English, with two sections:

- `## Departures from approved Chinese`: one item for each departure under section 8, giving the unit, the approved Chinese, the delivered Chinese and the reason. One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point where a source disagrees with another file or cannot be right as section 3 describes. Say where it is (file and location), what it says, what it conflicts with and why, what the Chinese does, and what you need us to confirm.

Queries cover substance, not style.
