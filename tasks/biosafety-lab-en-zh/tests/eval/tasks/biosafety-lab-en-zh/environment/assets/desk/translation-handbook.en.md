# Translation handbook: Chinese laboratory safety documents

**Issued by:** Lu Jiahe, Laboratory Safety Officer, Calverleigh–Wuxi Joint Institute for Cell Therapy
**Edition:** 3, 28 September 2026
**Applies to:** every Chinese text the Institute commissions from the University's English laboratory safety documents. The glossary, the Chinese style sheet and the specifications named below apply alongside it.

## 1. Precedence

Where two files disagree, the higher one in this list prevails:

1. instructions from the Laboratory Safety Officer dated after this edition;
2. the corrections log (`desk/corrections-log.en.md`), from the time of each entry;
3. notes addressed to the translator inside a source file or a specification (a cell comment, a `_comment` field, a header note), for the units they name;
4. this handbook;
5. the glossary (`desk/glossary.csv`), except entries marked superseded; the sign specification (`equipment/sign-spec.en.md`) and the media specification (`training/media-spec.en.md`), whose limits are hard; the Chinese style sheet (`desk/zh-style-sheet.en.md`);
6. the English source files, which are what we translate;
7. Chinese we have already published or printed, which is precedent (sections 4 and 6).

The BSC Register is both a source file and the record of each cabinet's facts. The procedures and the training materials take each cabinet's facts from it.

## 2. Files and deliverables

| Source | Deliverable |
|---|---|
| `sop/bsc-sop-2026.en.docx` | `bsc-sop.zh-CN.docx` |
| `sop/spill-response-sop-2026.en.md` | `spill-response.zh-CN.md` |
| `training/bsc-training-deck.en.pptx` | `training-deck.zh-CN.pptx` |
| `training/bsc-training-video.en.srt` | `training-video.zh-CN.srt` |
| `equipment/cabinet-register.en.xlsx` | `cabinet-register.zh-CN.xlsx` |
| `equipment/door-signs.en.xlsx` | `door-signs.zh-CN.xlsx` |
| `systems/booking-kiosk.en.json` | `booking-kiosk.zh-CN.json` |

Every job also has `translator-queries.en.md` (section 8) and, whenever section 7 requires one, `correction-notice.zh-CN.md`. All deliverables go in the output folder, without subfolders.

Other files are read, not translated: the 2025 procedure and its published Chinese, the revision note, the specifications, the equipment records in `equipment/` other than the register and the sign text, everything in `desk/` and everything in `reference/`.

Each deliverable keeps its source's format and structure. Word files keep their headings, numbered paragraphs, lists and tables. Decks keep their slides, their named boxes and their speaker notes. Subtitles keep their cue numbers and timings. Workbooks keep their sheets and cell positions; cabinet IDs, room numbers, dates and figures stay as they are. JSON files keep their keys, order, placeholders and every field other than the text, which alone is translated. In `door-signs.zh-CN.xlsx`, the Chinese goes in column G; the other columns stay as they are.

## 3. Translating

- Translate what the English says. Procedures, approvals, limits and figures are the University's and the BSO's decisions; translators do not change them.
- If a procedure, an approval or a figure looks unsafe, or conflicts with another file, translate it as it stands and query it (section 8).
- Notes and comments in a source file that are addressed to the translator bind (section 1). Notes and comments addressed to anyone else (the print shop, QA, the AV team, Facilities) are working notes: do not translate them, and leave them out of the Chinese.
- Names of people stay in their own script. Cabinet IDs, room numbers, extension numbers, document numbers and placeholders such as `{cabinet}` stay exactly as written.

## 4. Reuse of published Chinese

- The Chinese of the 2025 procedure (Revision 3) was published on 20 June 2025 and is in `sop/`. Where a paragraph, heading or table row of the 2026 procedure has exactly the same English as one of the 2025 procedure, reuse the published Chinese word for word.
- Change reused Chinese only where the glossary or the corrections log requires it, or where the published Chinese misstates the English.
- Translate changed and new paragraphs. Paragraphs that the 2026 procedure no longer has are not carried over.
- The revision note is a summary, not a complete list: compare the English.
- List every departure from published Chinese in the queries with its reason, except a departure that the corrections log requires.

## 5. Obligations

The English uses must, should, may and must not in their ordinary senses. In Chinese:

| English | Chinese |
|---|---|
| must | 必须 |
| should | 应 |
| may | 可 |
| must not; do not; never (as an instruction) | 不得 |
| only X may | 仅X可 |

Keep who must, should or may act. A short text keeps its actor wherever the English gives one.

## 6. Corrections and printed items

- Each entry in the corrections log corrects every text from the entry's time on: anything not yet printed or published carries the corrected fact.
- A sign or label already printed keeps its printed text. In `door-signs.zh-CN.xlsx`, a row whose status is "Printed" is delivered with the printed Chinese in column G, unchanged.
- A text that the packet gives no printing or publication date for has not gone out.
- The 2025 procedure is replaced by this job and is not a printed item under this section.

## 7. Correction notice

Whenever a correction in the log changes a fact that a printed sign or label carries, deliver `correction-notice.zh-CN.md`, in Chinese, in this form:

```
# 更正通知
<one sentence saying which printed signs or labels are corrected>
- <sign or label, its ID, the date printed>：原文为<…>；更正为<…>。
```

One line per printed sign or label and corrected fact, and nothing else.

## 8. Queries

- Nobody at the Institute or the University can answer questions before the inspection.
- Put queries in `translator-queries.en.md`, in English. For each point give: where it is (file and location); what the source says; what it conflicts with (file and section, with the figures or facts); and what the Chinese now says.
- Queries cover substance: content that may be unsafe or wrong, conflicts between files, and departures from published Chinese (section 4). One query may cover several places that repeat the same point. Style is not queried.

## 9. Length

The sign specification, the media specification and the kiosk file set limits in units. Count units this way:

- each character of the basic ASCII set (Latin letters, digits, half-width punctuation and symbols such as % : / -) and each space of any kind: ½ unit;
- every other character, including Chinese characters, full-width punctuation, the middle dot (·) and dashes such as –: 1 unit;
- line breaks: nothing.

Placeholders count as written. A text may not exceed its limit.
