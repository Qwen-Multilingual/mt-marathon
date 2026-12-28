# Xiuchuan News English: translation handbook

**From:** Wilhelmina Dancey, Chief Editor, Xiuchuan News English
**Edition:** 1 September 2026
**Applies to:** every job in which we translate the Chinese desk's copy for the English app and site. The style sheet, the glossary, the platform specification and the subtitle specification apply alongside it.

## 1. Folders and what is translated

- `copy/` holds the Chinese desk's copy for the package: the main story (DOCX), the live updates (Markdown), the push alerts and the social cards (JSON). Translate all of it.
- `graphics/` holds the graphics desk's workbooks: the explainer graphic text and the site timeline (XLSX). Translate the text cells.
- `video/` holds the script of the video clip with its timings (SRT) and the subtitle specification. Subtitle the clip.
- `institute/` holds what the excavating institute and the laboratory it commissioned issued, and our reporter's transcript of the institute's briefing. These are the record of what the institute, its staff and the laboratory said, found, dated, planned and expected. They are read, not translated.
- `previous/` holds our earlier story on the site in Chinese, the English we published from it, and the Chinese desk's note on what today's story carries over. Read, not translated.
- `reference/` holds extracts of state texts on cultural relics, for checking the terms the copy uses. Read, not translated.
- `desk/` holds our rules and records: this handbook, the style sheet, the glossary, the platform specification, the email thread for the job, the Chinese desk's corrections log and other desk notes.

## 2. Deliverables

- One English file for each Chinese file in `copy/`, `graphics/` and `video/` (except the subtitle specification), named after it with `.en` in place of `.zh-CN`: `main-story.zh-CN.docx` becomes `main-story.en.docx`. Put every deliverable directly in the output folder, without subfolders.
- Also `correction-notice.en.md` (section 6) and `translator-queries.en.md` (section 8).
- Each deliverable keeps its source's format and structure:
  - DOCX: one English paragraph for each Chinese paragraph, in the same order and with the same styles; tables keep their rows and cells. In a printed interview, 问 is "Q:" and the speaker's name label is her or his family name with a colon (for example "Wang:").
  - Markdown: the same headings, lists and paragraphs. In the live updates, each entry keeps its time stamp heading as the Chinese gives it.
  - JSON: the same keys, items and order. Translate the text fields the platform specification names; copy every other field unchanged, except `lang`, which you set to `en`.
  - XLSX: the same sheets, rows, columns and cells. Translate the text cells; keep IDs and numbers as they are.
  - SRT: as the subtitle specification sets out.

## 3. Precedence

Where our files disagree, the higher item wins:

1. The corrections log, for each entry from its time (section 5).
2. Instructions from the chief editor of the English service dated after this edition of the handbook. They prevail over this handbook and the specifications.
3. Notes in a source file addressed to 英文部 (the English service) or to the translator, whether in the text, a `_comment` field or a cell comment (section 7).
4. The glossary for the terms it lists, except rows marked 停用 (superseded); this handbook and the style sheet; the platform and subtitle specifications. Their limits are hard.
5. English we have already published: precedent only (section 4).

We translate the Chinese copy as it stands. We never correct it in translation except as items 1 to 3 direct. Where the copy says something that a document in `institute/`, another file or established fact contradicts, translate the copy as it stands and query the point (section 8). For what the institute, its staff and the laboratory said, the documents in `institute/` are the record.

## 4. Reusing published English

- A unit is one paragraph of the main story.
- Where a unit's Chinese is the same as in the earlier story in `previous/`, reuse its published English verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published English uses a term the glossary now marks superseded, or it says something different from its Chinese as the style sheet reads it. Then change only what is needed and list the departure in the queries.
- A changed unit is translated from its current Chinese. A new unit is translated.
- The Chinese desk's note in `previous/` says which units it carried over; compare the Chinese yourself.

## 5. Corrections and the timing rule

- The Chinese desk records corrections in `desk/corrections-log.zh-CN.md`. Each entry applies to all desk copy, in Chinese and English, from its time, whatever the file. Documents in `institute/` are never corrected by it.
- Copy that has not been sent or published at the time of an entry is corrected in translation.
- Push alerts and social cards go out in both editions at once: when the Chinese desk sends a push or publishes a card, our app sends or publishes it in English too, and the app's history shows the English from your file. An item therefore counts as sent or published in English from the time its `status` and `sent_at` or `published_at` say it went out.
- An item sent or published before an entry keeps its text: translate it as it stood when it went out, with the facts it carried then. Everything else in the package (the story, the live updates, the graphic, the timeline, the subtitles and every push or card not yet out) is published with this job and is corrected.

## 6. Correction notice

Write `correction-notice.en.md` in English for the readers' corrections page:

- a heading, `# Corrections`;
- one bullet for each item already sent or published that carries a fact a later corrections-log entry corrects, in this form:
  `- **{item}** ({sent or published} {date}, {time} Beijing time): it said {what it said}. Correct: {the correct fact}.`
  The item is named as readers know it: a push by its English title, a card by its English headline;
- a closing line: `All other items are correct as sent.`

The notice covers only facts that the corrections log corrects. Other problems go into the queries.

## 7. Notes in source files

- Notes addressed to 英文部 or to the translator are instructions to you (section 3, item 3). Follow them; do not carry them into the English.
- Notes addressed to anyone else (值班编辑 the duty editor, 图片组 the picture desk, 图表组 the graphics desk, 设计, 视频组 and the like), whether inside a source file or as a note in `desk/`, are working notes for them. Do not translate them, carry them into the English or act on them.
- No English deliverable carries `_comment` fields, cell comments or notes.

## 8. Queries

- Nobody at the English service or the Chinese desk is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from published English`: one item for each departure under section 4, giving the unit, the published English, the delivered English and the reason (the glossary row, or the style-sheet rule). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where the Chinese copy disagrees with a document in `institute/` or another file, or says something that cannot be right. Say where it is, what it says, what it conflicts with and why, and how you translated it.
- Queries cover substance, not style.

## 9. Push and card style

- Headlines, card headlines and push titles in sentence case. A push title may drop articles.
- In push and card bodies, the source of a statement may be given as a colon lead-in after its name ("Museum: …", "Curator: …") instead of a reporting verb, to save space.
