# Yuanchuan Daily English: translation handbook

**From:** Ruth Calder, Editor, Yuanchuan Daily English
**Edition:** 1 September 2026
**Applies to:** every job in which we translate the Chinese desk’s copy for the English edition. The style sheet, the names and terms sheet, the subtitle specification and the platform specification apply alongside it.

## 1. Folders

- `story/` holds the Chinese desk’s current story package: the feature (DOCX), the news brief, the reader Q&A and the commentary (Markdown), and the desk’s update log. `story/trial-day/` holds the earlier version of the feature in Chinese and the English we published from it. The earlier version and the update log are read, not translated.
- `video/` holds the explainer script with its timings (SRT) and the subtitle specification.
- `social/` holds the push alerts and social cards (JSON) and the platform specification.
- `data/` holds the data desk’s workbook (XLSX).
- `desk/` holds our rules and records: this handbook, the style sheet, the names and terms sheet, the email thread for the job and the Chinese desk’s corrections log.
- `reference/` holds the court’s judgment and the legal texts our copy relies on. They are not translated.

## 2. Deliverables

- One English file for each Chinese file in `story/` (except the update log), `video/`, `social/` and `data/`, named after it with `.en` in place of `.zh-CN` (`feature.zh-CN.docx` becomes `feature.en.docx`). Put every deliverable directly in the output folder, without subfolders.
- Also `correction-note.en.md` (section 6) and `translator-queries.en.md` (section 8).
- Each deliverable keeps its source’s format and structure:
  - DOCX: one English paragraph for each Chinese paragraph, in the same order and with the same styles (title, subtitle, headings, body).
  - Markdown: the same headings, lists and paragraphs.
  - SRT: as the subtitle specification sets out.
  - JSON: the same keys, items and order. Translate `title`, `body`, `kicker` and `headline`; copy every other field unchanged, except `lang`, which you set to `en`.
  - XLSX: the same sheets, rows and columns. Translate the text cells; keep every figure and formula as it is. Name the sheets 时间线 `Timeline`, 金额 `Sums` and 人物与机构 `People and organisations`. In the Date column of the timeline, write dates as the style sheet gives them (section 6 of the style sheet).

## 3. Precedence

Where our files disagree, the higher item wins:

1. The corrections log, for each entry from its time (section 5).
2. Instructions from the editor of the English edition dated after this edition of the handbook. They prevail over this handbook and over the style sheet.
3. For what the court found and ordered: the judgment in `reference/`. For what the law says: the legal texts in `reference/`.
4. Notes in a source file addressed to 英文版 (the English edition) (section 7).
5. The names and terms sheet for the names and terms it lists, except rows marked superseded; the style sheet; the subtitle and platform specifications. Their limits are hard.
6. English we have already published: precedent only (section 4).

We translate the Chinese copy as it stands. We never correct it in translation except as items 1, 2 and 4 direct. Where the copy says something that the judgment, a legal text or another file that governs it contradicts, translate the copy as it stands and query the point (section 8).

## 4. Reusing published English

- A unit is one paragraph of the feature (a title, subtitle, byline, heading or body paragraph).
- Where a unit’s Chinese is the same as in the trial-day version, reuse its published English verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published English uses a term the names and terms sheet now marks superseded, or it says something different from its Chinese, as the files that govern it read it. Then change only what is needed and list the departure in the queries.
- A changed unit is translated from its current Chinese. A new unit is translated. A unit the update removed is not delivered.
- A change that the corrections log requires in a reused unit is not a departure and needs no query.

## 5. Corrections and the timing rule

- The Chinese desk records corrections in `desk/corrections-log.zh-CN.md`. Each entry applies to all copy, in Chinese and English, from its time, whatever the file.
- Copy that has not been sent or published at the time of an entry is corrected in translation.
- Alerts and cards go out in both editions at once: when the Chinese desk sends or publishes an item, our English app sends or publishes it too, and the app's history shows it in English. An item therefore counts as sent or published in English from the time its `status` and `sent_at` or `published_at` say it went out.
- An item that was sent or published before the entry keeps its text: translate it as it stood when it went out, with the facts it carried then. Stories we have already published in English stay as published.
- Each correction that reaches an item already sent or published in English goes into the correction note (section 6).

## 6. Correction note

Write `correction-note.en.md` in English for the readers’ corrections page:

- a heading, `# Corrections`;
- one bullet for each item already sent or published that carries a fact a later corrections-log entry corrects, in this form:
  `- **{item}** ({sent or published} {date}): it said {what it said}. Correct: {the correct fact}.`
  The item is named as readers know it: the alert or card by its text, a story by its headline;
- a closing line: `All other copy is correct as published.`

The note covers only facts that the corrections log corrects. Other problems we find in published English go into the queries (section 8), and the editor decides on them.

## 7. Notes in source files

- Notes addressed to the desk or to production staff (值班编辑, 版面, 图表组 and the like), whether in 【】 in the text or as cell notes, are working notes. Do not translate them or carry them into the English.
- A note addressed to 英文版 is an instruction to you (section 3, item 4). Follow it; do not carry it into the English either.
- The English workbook carries no cell notes.

## 8. Queries

- Nobody at the English edition or the Chinese desk is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from published English`: one item for each departure under section 4, giving the unit, the published English, the delivered English and the reason (the names and terms sheet row, or the file and passage that the departure follows). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where the Chinese copy disagrees with a file that governs it, or where its statements cannot all be true. Say where it is, what it says, what it conflicts with (file and section, article or row) and how you translated it.
- Queries cover substance, not style.
