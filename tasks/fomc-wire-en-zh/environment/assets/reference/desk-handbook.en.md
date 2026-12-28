# Chinese Service desk handbook

**From:** Ruth Calloway, editor, Larchgate Wire Chinese Service
**Edition:** 4, 1 September 2026
**Applies to:** every package the Chinese Service translates from the English desk. The style sheet, the alerts specification and the glossary apply alongside it.

## 1. Authority

Where two rules differ, the earlier item in this list prevails:

1. Instructions from the editor dated after this edition prevail over it.
2. A note addressed to us (the Chinese Service or our translator) inside a file is an instruction. It binds for that file, or for the copy it names, and there it prevails over the general rules of this handbook, the style sheet and the alerts specification.
3. The Fed's own documents (statements, implementation notes, minutes, projections materials, speeches and press-conference transcripts) govern what the Fed and its officials said, decided and projected.
4. The glossary governs the terms it lists, except entries whose status is superseded. The style sheet and the alerts specification govern form; their limits are hard.
5. The desk's corrections log governs desk copy from each entry's time (section 5).
6. Chinese we have already published or approved is precedent (section 5). Where it differs from the glossary or the Fed's documents, they prevail.

Notes addressed to anyone else (EDS notes to editors, notes to producers, the graphics desk or QA) are not instructions to us. No note of either kind is copy: we never translate a note or carry it into the Chinese. In a JSON deliverable, a field holding a note may be dropped or copied unchanged.

## 2. The package

The package arrives in the desk's folders:

- `fed/`: the Fed's texts released tonight. Translate them in full.
- `desk/`: tonight's desk copy, the desk's corrections log and the messages about the package. Translate the desk copy: stories, highlights, alerts, the factbox, app tiles, chart captions and quote cards. When a story has been filed more than once, translate the latest filing only; earlier filings are reference. The corrections log and the messages are applied, not translated.
- `published/`: Chinese we have already published, and earlier approved Chinese. Reference and precedent; never retranslated.
- `reference/`: rules and background. Read, not translated.

Each deliverable keeps its source's format and structure: Word files keep their headings, lists and paragraphs; workbooks keep their sheets and cells; JSON files keep their keys, ids and order, with only the text fields translated; Markdown files keep their lines and lists.

Deliverables are named after their sources, with `.zh-CN` in place of `.en`. A story filed more than once drops its filing number: `<name>-<n>.en.docx` becomes `<name>.zh-CN.docx`. Every package also has `desk-queries.en.md`, and a `correction-notice.zh-CN.md` whenever section 5 requires one. Everything goes in the output folder, without subfolders.

## 3. Desk copy

- Everything the English desk files is desk copy. Desk copy is final once filed and is translated as filed: we do not correct, update, soften or complete it in Chinese, except as the corrections log requires (section 5) or a note to us in the file says (section 1).

## 4. Queries

- Nobody on the desk is available for questions before publication.
- Where desk copy disagrees with the Fed's documents, translate the copy as it stands and list the point in `desk-queries.en.md`, in English, as a numbered point: where it is, what the copy says and what the Fed's documents say. The desk decides; we do not.
- List there too every place where our Chinese departs from published Chinese in a paragraph whose English is unchanged (section 5): where it is, what the published Chinese says and why it changes.
- Queries cover substance, not style. One point may cover several files that repeat the same claim.

## 5. Write-throughs and corrections

**Write-throughs.** A later filing of a story replaces the earlier one.

- Where a paragraph's English is unchanged from the filing whose Chinese we published, reuse the published Chinese word for word, unless the glossary or the Fed's documents require otherwise.
- Translate changed and new paragraphs. Paragraphs the later filing removes are dropped.
- Any other deliverable that quotes the same words as published Chinese uses the published wording, unless it misrenders its source.

**Corrections.** Each entry in the corrections log corrects desk copy from the entry's time on.

- A correction applies to every piece of copy that carries the corrected fact and has not gone out before the entry's time: we translate the corrected fact, not the one filed.
- Our live desk sends the Chinese of each alert on our feeds at the time in its `sent` field; the package's Chinese is the archive copy. An alert whose `sent` time is earlier than the entry went out uncorrected: its Chinese keeps the fact as sent, and the correction notice records it. Copy without a `sent` time has not gone out.

**Correction notice.** Whenever our delivery changes, in substance, Chinese we have already published or sent (a fact, a figure, a name, a term, an attribution or a qualifier), deliver `correction-notice.zh-CN.md` in this form, in Chinese, with times in Beijing time:

```
# 更正说明
<one sentence: the Chinese copy that is updated or corrected tonight>
- <the piece, its publication or sending time, and the part>: it said <...>; it now says <...> (or: the correct <...> is <...>).
```

One line per change, and nothing else: update slugs, new material a later filing adds and paragraphs it removes are not listed.
