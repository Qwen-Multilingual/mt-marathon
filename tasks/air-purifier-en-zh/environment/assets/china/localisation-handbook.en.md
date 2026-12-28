# Localisation handbook: Brantmoor in mainland China

**From:** Ke Yutong, China marketing lead, Brantmoor Home Appliances (Shanghai) Co., Ltd.
**Edition:** 4, 1 October 2026
**Applies to:** every Chinese piece we commission from HQ's English. The claims sheet, the platform and pack specification, the glossary and the corrections log apply alongside it.

## 1. Authority and precedence

Where two files disagree, the higher one in this list prevails:

1. instructions from the China marketing lead dated after this edition, including by email;
2. the corrections log (`china/corrections-log.en.md`), from the time of each entry;
3. the claims sheet (`china/claims-sheet.en.md`);
4. notes and comments in HQ's files that are addressed to translators or to China copy (section 7);
5. the glossary (`china/glossary.csv`), except entries marked superseded; the platform and pack specification (`china/platform-pack-spec.en.md`), whose limits are hard;
6. HQ's launch kit (`global/`), which is the content we translate;
7. Chinese we have already published or printed (`published/`), which is precedent (section 4).

## 2. Files and deliverables

- `global/`: HQ's launch kit. Translate the files in the table below. HQ's change note and app feature list are read, not translated.
- `china/`: our rules and records. Read, not translated.
- `published/`: Chinese already published or printed, with English where we have it. Read and reused (sections 4 and 5), never retranslated.
- `reference/`: background on the advertising rules. Read, not translated.

| Source in `global/` | Deliverable |
|---|---|
| `product-pages.en.md` | `product-pages.zh-CN.md` |
| `press-release.en.docx` | `press-release.zh-CN.docx` |
| `launch-deck.en.pptx` | `launch-deck.zh-CN.pptx` |
| `spec-sheet.en.xlsx` | `spec-sheet.zh-CN.xlsx` |
| `listing-copy.en.json` | `listing-fields.zh-CN.json` |
| `carton-panels.en.xlsx` | `carton-panels.zh-CN.xlsx` |
| `showroom-film.en.srt` | `showroom-film.zh-CN.srt` |
| `social-posts.en.json` | `social-posts.zh-CN.json` |

Every package also has `translator-queries.en.md` (section 8), and `correction-notice.zh-CN.md` whenever section 6 requires one. All deliverables go in the output folder, without subfolders.

Each deliverable keeps its source's format and structure: Markdown and Word files keep their headings, paragraphs, lists and tables; decks keep their slides, their named boxes and their speaker notes; workbooks keep their sheets and cell positions, with figures as numbers; JSON files keep their keys, ids and order, with only the text values translated; subtitles keep their cue numbers and timings.

## 3. Adapting HQ's copy

3.1 **Claims.** Wherever HQ's copy makes a claim the claims sheet lists, use its approved Chinese and carry its conditions, in fields with limits as much as in running text. Claims the claims sheet does not use in China are handled as its section 5 sets out.

3.2 **Figures** come from the spec sheet as the corrections log corrects it.

3.3 **Claims nobody has settled.** A claim that the claims sheet does not settle is translated as it stands. If you think it may not hold on our own figures, translate it as it stands and query it (section 8). Claims review decides before anything is published; translators do not rewrite claims.

3.4 **Names.** Brantmoor stays in Latin letters; there is no Chinese brand name. Model names are written exactly as the claims sheet gives them. In fields with limits (platform and pack specification), the brand may be left out where the model name is given.

3.5 **Obligations.** must → 须; must not, do not, never → 不得 or 请勿; should → 应; may (permission) → 可. Keep the strength of the English: an instruction does not become advice, and advice does not become an instruction.

3.6 **Address.** Product pages, the press release, the spec sheet, store listings and cartons address the buyer as 您. Social posts and the showroom film address the viewer as 你. Speaker notes address the room as 大家 or 各位.

3.7 **Numbers and units.** Arabic numerals. Units as symbols (m³/h, m², dB(A), µm, W, kg) or their Chinese names; a space between a figure and its unit is optional. Dates as 2027年3月5日 (a year may be left out where it is clear).

## 4. Reuse of published Chinese

- Where a heading, paragraph, list item or table row of HQ's new copy has exactly the same English as one whose Chinese we have published, reuse the published Chinese word for word, unless the glossary, the claims sheet or the corrections log requires otherwise. Change only what they require.
- Translate changed and new units. Units that HQ's new copy no longer has are not carried over.
- HQ's change note summarises; it is not a complete list of changes. Compare the English.
- Every departure from published Chinese that the corrections log does not require is listed in the queries, with its reason.

## 5. Corrections and items already out

- Each entry in the corrections log corrects all copy from the entry's time on: copy that has not been published, printed or sent carries the corrected fact.
- An item published, printed or sent before the entry keeps its text. Where a deliverable holds such an item (for example a row of the carton workbook marked as printed), deliver it exactly as it went out. The correction notice covers it.
- Copy without a publication, print or sending time has not gone out.

## 6. Correction notice

Whenever a correction in the log changes a fact that an item already published, printed or sent carries, deliver `correction-notice.zh-CN.md`, in Chinese, in this form:

```
# 更正说明
<one sentence saying which items are corrected>
- <the item, where it went out, and when, in Beijing time>：原为<…>；更正为<…>。
```

One line per item and corrected fact, and nothing else: copy corrected before it goes out, glossary changes and other departures are not listed.

## 7. Notes in HQ's files

- Notes and comments in HQ's files (workbook cell comments, speaker notes marked as notes, JSON `_note` fields) that are addressed to translators or to China copy are instructions: they bind for the copy they name.
- Notes addressed to anyone else (the print shop, QA, the events team, store operations) are not ours: do not translate them and do not carry them into the Chinese files. Translate the copy around them as it stands.

## 8. Queries

- Nobody at Brantmoor can answer questions before claims review.
- Put queries in `translator-queries.en.md`, in English. For each point give where it is (file and location), what the copy says, what it conflicts with (file and section, with the figures), and what the Chinese now says.
- Queries cover substance: claims that may not hold, and departures from published Chinese (section 4). One query may cover several files that repeat the same point. Style is not queried.
