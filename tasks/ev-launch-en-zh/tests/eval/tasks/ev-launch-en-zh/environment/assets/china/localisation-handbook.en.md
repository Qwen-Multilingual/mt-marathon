# Beiyu localisation handbook: Haldrun launch materials

**From:** Qiao Mingyue, China marketing lead, Beiyu Auto Import (Shanghai) Co., Ltd.
**Applies to:** every Chinese piece Beiyu commissions from HQ's English for mainland China. The claims sheet, platform specification, brand-voice guide and glossary apply alongside it.

## 1. Authority and precedence

Where two files disagree, the higher one in this list prevails:

1. the corrections log (`china/corrections-log.en.md`), from the time of each entry;
2. the claims sheet (`china/claims-sheet.en.md`): every figure, version name, price, offer, ordering and warranty term, contact and disclaimer for China, and the claim wording rules;
3. the glossary (`china/glossary.csv`), except entries marked superseded; the platform specification (`china/platform-spec.en.md`), whose limits are hard; the brand-voice guide (`china/brand-voice-guide.en.md`);
4. HQ's launch kit (`global/`), which is the content we translate;
5. Chinese we have already published (`published/`), which is precedent (section 4).

## 2. Files and deliverables

The package arrives in our folders:

- `global/`: HQ's launch kit. Translate the press kit, the charging guide, the launch deck with its speaker notes, the configurator strings, the spec sheet, the showroom film script (as subtitles) and the social posts. HQ's change note is read, not translated.
- `china/`: our rules and data. Read, not translated.
- `published/`: Chinese we have already published, with its English. Read and reused (section 4), never retranslated.
- `reference/`: background. Read, not translated.

| Source in `global/` | Deliverable |
|---|---|
| `press-kit.en.docx` | `press-kit.zh-CN.docx` |
| `charging-guide.en.docx` | `charging-guide.zh-CN.docx` |
| `launch-deck.en.pptx` | `launch-deck.zh-CN.pptx` |
| `configurator.en.json` | `configurator.zh-CN.json` |
| `spec-sheet.en.xlsx` | `spec-sheet.zh-CN.xlsx` |
| `showroom-film.en.srt` | `showroom-film.zh-CN.srt` |
| `social-posts.en.json` | `social-posts.zh-CN.json` |

Every package also has `translator-queries.en.md` (section 7), and `correction-notice.zh-CN.md` whenever section 6 requires one. All deliverables go in the output folder, without subfolders.

Each deliverable keeps its source's format and structure: Word files keep their headings, lists, tables and paragraphs; decks keep their slides, their named boxes and their notes; JSON files keep their keys, ids and order, with only the text values translated; workbooks keep their sheets, cell positions and formulas; subtitles keep their cue numbers and timings.

Notes in square brackets addressed to markets, editors or developers are working notes, not copy. Act on them where our rules agree, and leave them out of the Chinese.

## 3. Adapting HQ's copy

- **Figures and terms.** HQ's copy carries EU figures, EU version names, EU prices and EU terms. Replace each with the claims sheet's China figure, version name, price or term wherever it appears, in subtitles, speaker notes and spreadsheet cells as much as in running text.
- **Claims.** Claims the claims sheet does not settle are translated as they stand. If one may not hold for China on the claims sheet's figures or terms, translate it as it stands and query it (section 7). Beiyu's claims review decides before anything is published; translators do not rewrite claims.
- **Contacts.** HQ's media contacts and websites give way to ours (claims sheet 8).

## 4. Reuse of published Chinese

- Where a paragraph of HQ's new copy has exactly the same English as a paragraph whose Chinese we have published, reuse the published Chinese word for word, unless the glossary, the claims sheet or the corrections log requires otherwise. Change only what they require.
- Translate changed and new paragraphs. Paragraphs that HQ's new copy no longer has are not carried over.
- HQ's change note is a summary, not a complete list of changes: compare the English.
- Every departure from published Chinese is recorded. A departure that the corrections log requires is covered by the correction notice (section 6). Every other departure is listed in the queries (section 7), with its reason.

## 5. Corrections and items already out

- Each entry in the corrections log corrects all copy from the entry's time on: copy that has not gone out carries the corrected fact.
- An item published or sent before the entry keeps its text. In `social-posts.zh-CN.json`, a post that has a `published_at` time is delivered exactly as published (`published/teaser-posts.zh-CN.json`): the same text in every field and the same time. The correction notice covers it.
- Copy without a publication or sending time has not gone out.

## 6. Correction notice

Whenever a correction in the log changes a fact that Chinese we have already published carries, deliver `correction-notice.zh-CN.md`, in Chinese, in this form:

```
# 更正说明
<one sentence saying which published Chinese is corrected>
- <the item, where it was published, its publication time in Beijing time>：原文为<…>；更正为<…>。
```

One line per item and corrected fact, and nothing else: copy that we correct before it goes out, glossary changes and other departures are not listed.

## 7. Queries

- Nobody at Beiyu or HQ can answer questions before the files go to claims review.
- Put queries in `translator-queries.en.md`, in English. For each point give where it is (file and location), what the copy says, what conflicts with it (file and section, with the figures), and what the Chinese now says.
- Queries cover substance: claims that may not hold for China, and departures from published Chinese (section 4). One query may cover several files that repeat the same point. Style is not queried.
