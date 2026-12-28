# Translation handbook: Qingyuan agreement package

**From:** Mark Treadwell, Legal Operations Manager, Calderbrook Instruments Ltd
**Edition:** 2, 1 October 2026
**Applies to:** the Chinese versions of our distribution agreement with Hangzhou Qingyuan Scientific Instruments Co., Ltd. and of the documents that go with it. Our Chinese translation conventions and the defined-term list apply alongside it.

## 1. Folders

- `handbook/` holds our rules: this handbook, our Chinese translation conventions and the defined-term list agreed by both parties' counsel. Nothing in it is translated.
- `contract/` holds the English execution version of the agreement, which is translated, counsel's memo on its translation and our approved clause bank.
- `companion/` holds the companion documents, all translated: the distributor manual, the covering letter, the key-terms summary for Qingyuan's CRM, the app reminders and the CW-520 datasheet, with the manual's change note. `companion/edition-4/` holds the previous edition of the manual in English and in the Chinese we published in August; it is read, not translated.
- `qingyuan/` holds files from Qingyuan: its CRM specification, its comments on an earlier draft and the export of app reminders already sent. They are read, not translated.
- `correspondence/` holds our emails about this job and the corrections log. `reference/` holds reference law. Neither is translated.

## 2. Deliverables

- `agreement.zh-CN.docx` from the execution version.
- One Chinese file for each English file in `companion/` (the change note excepted), named after it with `.zh-CN` in place of `.en`, in the same format: `key-terms.zh-CN.xlsx`, `distributor-manual.zh-CN.docx`, `cover-letter.zh-CN.docx`, `app-reminders.zh-CN.json` and `cw-520-datasheet.zh-CN.docx`.
- `correction-notice.zh-CN.md` (section 6) and `queries.en.md` (section 7).
- Put every deliverable directly in the output folder, without subfolders. Each keeps its source's structure: sections, numbering, tables and rows; in the app reminders, translate `title` and `body` and copy every other field unchanged.

## 3. Precedence

1. The corrections log, for each entry from its time (section 6).
2. The execution version for every term, figure, date and cross-reference of the agreement, and counsel's memo for how the agreement is translated, including the use of the clause bank.
3. The defined-term list for the terms it lists, in every Chinese document, except rows whose status is superseded.
4. Our conventions for form; Qingyuan's CRM specification for the key-terms workbook and the app reminders, whose limits are hard. Amounts may take any form the conventions allow (paragraph 17).
5. Chinese that we published for an earlier edition is precedent only (section 5).

Qingyuan's comments, earlier drafts and our emails are background, except that instructions from legal operations or senior counsel dated after this edition prevail over it.

A note addressed to the translator inside a file (a comment, a cell note, a note field) binds for that file and prevails over this handbook's general rules and the conventions for that file. A note addressed to anyone else, such as a drafting note to another team, is not an instruction to the translator: do not translate it or carry it into the Chinese.

Source is translated as it stands. We never correct the English in translation, except as the corrections log directs. Where a source says something that a file governing it contradicts, or where its statements cannot all be true, translate it as it stands and query it (section 7).

## 4. Companion documents

- The manual, the letter and the datasheet are translated in full.
- The key-terms workbook and the app reminders follow Qingyuan's CRM specification: its layout, its limits and its counting rule. A summary or reminder keeps all the substance of its English: shorten the wording, not the content.
- Defined terms take the list's approved renderings in every companion document.

## 5. Reusing published Chinese

- In the manual, a unit is the title block, a section heading, a numbered paragraph or a table row.
- Where a unit's English is the same in Edition 5 as in Edition 4, apart from its paragraph number, reuse the Chinese we published for Edition 4 verbatim, with Edition 5's number. Do not retranslate, restyle or improve it.
- There are two exceptions: the published Chinese uses a term that the defined-term list now marks superseded, or it says something different from its English, as the files that govern it read it. Then change only what is needed and list the departure in the queries.
- A changed unit is translated from its current English. A new unit is translated. A unit that Edition 5 removed is not delivered.
- A change that the corrections log requires in a reused unit is not a departure and needs no query.
- An app reminder already sent keeps the Chinese it was sent with (section 6).

## 6. Corrections and the timing rule

- We record corrections made after a document was finalised in `correspondence/corrections-log.en.md`. Each entry applies to all copy, whatever the file, from its time.
- Copy that has not been sent or published at the time of an entry is corrected in translation.
- An item sent or published before the entry keeps its text: Qingyuan's staff see every app reminder in the WeCom message history as it was sent. Deliver a sent reminder with the Chinese in `qingyuan/app-reminders-sent.zh-CN.json`, verbatim.
- Each correction that reaches an item already sent goes into `correction-notice.zh-CN.md`, which Qingyuan's Business Systems team pushes to the same users. It is one WeCom text message within the notice limit in the CRM specification, in this form, one sentence per item:
  `【更正】{推送日期}推送的“{提醒标题}”称{原内容}。更正：{正确内容}。`

## 7. Queries

- Nobody at Calderbrook or at Qingyuan is available before the board meeting. Translate everything; never leave a unit untranslated or hold a file back.
- Write `queries.en.md` in English, with two sections:
  - `## Departures from published Chinese`: one item for each departure under section 5, giving the unit, the published Chinese, the delivered Chinese and the reason (the defined-term row, or the file and passage the departure follows).
  - `## Source queries`: one item for each point under section 3 where a source cannot stand as written. Say where it is, what it says, what it conflicts with (file and section, or the fact concerned) and how you translated it.
- Queries cover substance, not style.
