# Old City Lantern English: translation handbook

**From:** Hannah Pryce, consumer editor, Old City Lantern English
**Edition:** 1 September 2026
**Applies to:** every job in which a contractor translates the Chinese desk's consumer copy for Old City Lantern English. The English style sheet, the names sheet, the digital desk specification and the video desk specification, all in `style/`, apply alongside it.

## 1. Folders and what is translated

- `desk/` holds the Chinese desk's copy for the job: articles (DOCX), tables (XLSX), explainer notes (Markdown), push alerts and social cards (JSON), infographic labels (JSON), the subtitles of the desk's videos (SRT) and the desk's correction notices (Markdown). Translate all of it.
- `regulator/` holds the regulators' notices and announcements that our copy is based on, and any corrections the regulators have published to them. They are the record (style sheet section 1). Read them; do not translate them.
- `style/` holds our rules: this handbook, the style sheet, the names sheet and the two desk specifications.
- `mail/` holds the commissioning editor's notes for the job and correspondence we received, such as a company's letter. Read, not translated. A company's letter is the company's account, never a source of fact.

## 2. Deliverables

Put every deliverable directly in the output folder, without subfolders. One English file for each file in `desk/`:

| Chinese desk file | English deliverable |
|---|---|
| an article, `name.zh-CN.docx` | `name.en.docx` |
| a table, `name.zh-CN.xlsx` | `name.en.xlsx` |
| the explainer notes, `test-item-notes.zh-CN.md` | `test-item-explainer.en.md`, in the format the commissioning note sets out |
| alerts and cards, `name.zh-CN.json` | `name.en.json` |
| infographic labels, `name.zh-CN.json` | `name.en.json` |
| video subtitles, `name.zh-CN.srt` | `name.en.srt` |
| a correction notice, `name.zh-CN.md` | `name.en.md` (section 9) |

Also `translator-queries.en.md` (section 7). Each deliverable keeps its source's structure:

- Articles keep the Chinese layout (style sheet section 9). Tables keep the same sheet, rows and columns.
- Alerts, cards and infographic labels follow the digital desk specification; subtitles follow the video desk specification.
- No deliverable carries translator's notes, glosses of our own or `_comment` fields. Queries go in the queries file.

## 3. Authority and precedence

Where our files disagree, the higher item wins:

1. The Chinese desk's correction notices in `desk/`, each from its time (section 5).
2. Instructions from the consumer editor dated after this edition of the handbook, including the commissioning note for the job.
3. Notes in a desk file addressed to the English edition (英文版) or to the translator (译者) (section 6).
4. The names sheet, for every name it lists. It beats your own renderings.
5. This handbook, the style sheet and the two desk specifications. Their limits are hard.

Style sheet section 1 says how the regulators' notices bear on our Chinese copy: on the facts it lists, the notice governs. Beyond that the Chinese copy controls: no re-reporting, no added facts, no later developments and no comment of your own.

We translate the Chinese copy as it stands and never correct it in translation, except as a correction notice, style sheet section 1 or a note addressed to you directs; those changes need no query. Where the copy says something that a file in the packet, the law or established fact contradicts and no rule above settles it, or something that cannot be right, translate it as it stands and query it (section 7). Whatever you decide on a point, keep it the same in every deliverable that carries it.

## 4. Protected content

- Names in the names sheet's forms (style sheet section 2).
- Figures, units, sampling plans, standard codes and dates exactly as the record gives them (style sheet sections 4, 6 and 7).
- Words inside quotation marks: translated faithfully, never shortened to a paraphrase.
- Identifiers and machine fields: `id`, `type`, `kind`, `max`, `sent` and `scheduled` values; subtitle cue numbers and timings; ISO dates in tables.

## 5. Corrections and sent items

- When the Chinese desk corrects a fact after publication, it publishes a correction notice. Our files in `desk/` stay as the desk filed them; the notice says what changed and from what time. A correction applies to all copy that goes out after its time, in every file, whatever the file.
- Pushes and cards go out in both editions at once: when the Chinese desk sends a push or publishes a card, the English app sends or publishes ours at the same time. Until the contractor's file arrives, the duty editor sends a holding English version; your file then replaces it in the app's alert history and on the card pages, which readers can see.
- An item marked `sent` went out at that time. Translate it as it went out, with the facts it carried then: a correction published after its `sent` time, by the Chinese desk or by a regulator, does not reach it, because readers saw it then and we correct it in public, through the correction notice, never by quietly changing the record. Every other rule applies to it in full.
- Everything else in a job goes out after the job is delivered and carries every correction: the article, the table, the explainer, the infographic, the video and every item marked `scheduled`.

## 6. Notes in source files

- Notes addressed to 英文版 or 译者 are instructions to you (section 3, item 3). They bind for the file that carries them. Follow them; do not carry them into the English.
- Notes addressed to anyone else (美编 the designer, 视频组 the video desk, 值班编辑 the duty editor, 法务 our lawyer and so on) are working notes for them. Do not translate them, carry them into the English or act on them.

## 7. Queries

- Nobody is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English to the consumer editor: the heading `# Translator queries`, then one numbered item for each point section 3 asks you to query. In each item say where it is (file and paragraph, row, item, label or cue), what the Chinese says, what it conflicts with or why it cannot be right, and how you translated it. Write "No queries." under the heading if there are none.
- Queries cover substance, not style.

## 8. Short units

Push alerts, cards, infographic labels and subtitle cues have hard limits (desk specifications). In a short unit every fact, figure, date, status, source, actor, condition and qualifier of its Chinese must survive: who made, sold, supplied, found, disputed or did what; what the regulator established and what a company only says; and words such as 标称, 1批次, 均, 各, 仅, 已, 尚未, 未, 不得, 可能, 一般, 长期. If the English does not fit, shorten the wording, never the content.

## 9. Correction notices

Our corrections page carries every correction of the Chinese desk in full, including corrections to pieces whose English edition has not yet run. A correction notice runs on it in both editions: translate every sentence, keeping its heading, its time stamp and its paragraphs. Where it names a piece of ours, name it as English readers see it: the article by its English headline, a table by its English title and a push or card by its English title in your alerts file, word for word as in your deliverables.
