# Langang Evening News, English Edition: translation handbook

**From:** Shen Yiran, editor, English Edition
**Edition:** 1 September 2026
**Applies to:** every job in which a contractor translates the Chinese edition's copy for the English Edition. The style sheet, the names sheet and the specifications of the digital desk and the video desk, all in `style/`, apply alongside it.

## 1. Folders and what is translated

- `desk/` holds the Chinese edition's copy for the package: articles (DOCX), timelines (XLSX), the digital desk's push alerts, newsletter items and social cards (JSON), photo-gallery captions (JSON) and the video desk's Chinese subtitles for the clips we embed (SRT). Translate all of it: every paragraph, pull quote, caption, credit and fact-box item, every row, item, photo and cue.
- `official/` holds documents issued by the authorities: investigation reports, regulations, notices. Translate only the parts the commissioning editor marks in the job's note; everything else there is read, not translated.
- `style/` holds our rules: this handbook, the English style sheet, the names sheet and the two desk specifications.
- `mail/` holds the commissioning editor's note for the job and other correspondence. Read, not translated.

## 2. Deliverables

- One English file for each file in `desk/`, named after it with `.en` in place of `.zh-CN` (`report.zh-CN.docx` becomes `report.en.docx`); the sidebar or other piece the commissioning editor's note asks for from an official document, under the name the note gives; and `translator-queries.en.md` (section 7). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable keeps its source's structure:
  - Articles keep the Chinese layout (style sheet section 8).
  - Timelines keep the same sheet, rows and columns.
  - Push alerts, newsletter items and social cards follow the digital desk's specification.
  - Gallery captions keep the same keys, photos and order. Translate the gallery title and each photo's `caption` and `credit`; copy `id`, `file`, `orientation` and `published` unchanged. Limits and credit forms are in the digital desk's specification.
  - Subtitles follow the video desk's specification.

## 3. Authority and precedence

Where our files disagree, the higher item wins:

1. Instructions from the editor of the English Edition dated after this edition of the handbook, including the commissioning note for the job.
2. Notes in a source file addressed to the English Edition (英文版) or to the translator (译者) (section 6).
3. The names sheet, for every name it lists. It beats your own renderings.
4. This handbook, the style sheet and the two desk specifications. Their limits are hard.

The official documents are the record of what the authorities have established, found, decided and recommended, and of the final figures; the style sheet's update rule (section 5) says how that bears on our earlier copy. Otherwise the Chinese copy controls: no re-reporting, no added facts, no later developments and no comment of your own.

We translate the Chinese copy as it stands, and we never correct it in translation except as the update rule directs. Where the copy says something that an official document, another file or established fact contradicts, or that cannot be right, translate it as it stands and query it (section 7).

## 4. Pieces that ran before and published English

- An article, its photo gallery and the clips embedded in it run in English as they were published in Chinese, at their date: no later developments, statuses or findings are added (style sheet section 4), except the figures the update rule replaces in the copy it names.
- Where the English Edition has already published English for a unit (a paragraph, row, item, caption or cue), reuse it as published unless it breaks the names sheet or this handbook; then change only what is needed and list the change in the queries.

## 5. Protected content

- Names in the names sheet's English forms; names withheld with 某 exactly as style sheet section 2 sets out.
- Words inside quotation marks: translated faithfully, never shortened to a paraphrase or "updated".
- Identifiers and machine fields: `id`, `type`, `sent`, `file`, `orientation` and `published` values; subtitle cue numbers and timings; ISO dates in timelines.
- What a speaker says in a clip stays the speaker's (video desk specification).

## 6. Notes in source files

- Notes addressed to 英文版 or 译者 are instructions to you (section 3, item 2). Follow them; do not carry them into the English.
- Notes addressed to anyone else (图片组 the picture desk, 值班编辑 the duty editor, 版面 the layout desk, 视频组 the video desk and so on) are working notes for them. Do not translate them, carry them into the English or act on them.
- No English deliverable carries `_comment` fields or notes.

## 7. Queries

- Nobody is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English to the commissioning editor: the heading `# Translator queries`, then one numbered item for each point where the copy disagrees with an official document or another file, or says something that cannot be right. In each item say where it is (file and paragraph, row, item, photo or cue), what the Chinese says, what it conflicts with and why, and how you translated it. Write "No queries." under the heading if there are none.
- Queries cover substance, not style.

## 8. Short units

Push alerts, newsletter items, social cards, gallery captions and subtitle cues have hard limits (desk specifications). In a short unit every fact, figure, status, source, actor, condition and qualifier of its Chinese must survive: who says or did what, what is established and what is only claimed, and words such as 已, 尚, 仍, 初步, 据, 称, 约, 均, 所有, 未. If the English does not fit, shorten the wording, never the content.
