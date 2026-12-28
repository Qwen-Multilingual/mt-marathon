# Qichuan Developer Relations: translation handbook

**From:** Zhou Lan, Head of Developer Relations, Qichuan Software (Hangzhou) Co., Ltd.
**Edition:** September 1, 2026
**Applies to:** every job in which a contractor translates our Chinese developer content (portal documents, Developer Console strings, sample code and webinar decks) into English for international integrators. The portal content specification, the webinar template specification, the docs style sheet and terminology.csv, all in `style/`, apply alongside it.

## 1 Folders and what is translated

- `portal/` holds the Chinese files of the release for the English developer portal: the integration guide, the API reference, the error code catalog, the changelog, the FAQ and the sample client shipped with the guide. Translate all of them.
- `console/` holds the Chinese UI strings of the Qichuan Developer Console. Translate them.
- `webinar/` holds the decks of our webinars, with speaker notes. Translate them.
- `previous/` holds the previous release's Chinese files and the English we approved for them. They are our translation memory (portal specification §1): read, not translated.
- `style/` holds this handbook, the two specifications, the style sheet and the term list. Read, not translated.
- `mail/` holds correspondence about the job. Read, not translated.

## 2 Deliverables

- One English file for each file in `portal/`, `console/` and `webinar/`, named after it with `.en` in place of `.zh-CN` (`setup.zh-CN.md` becomes `setup.en.md`), and `translator-queries.en.md` (section 6). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable is a complete translation of its source into English for international integrators, in the same format and structure as the source. The portal specification says how our systems import each kind of file; decks stay editable, with speaker notes on every slide, as the webinar template sets out.

## 3 Authority and precedence

Where our files disagree, the higher item wins:

1. Instructions from the Head of Developer Relations dated after this edition of the handbook.
2. Notes in a source file addressed to the translator (译者). They bind for that file.
3. The portal specification, the webinar template specification, the docs style sheet and terminology.csv, for form, wording and limits. Their limits are hard.
4. Approved English in `previous/`, only as the portal specification's translation-memory rule allows.

The current Chinese is the source of record, and approved English never overrides it. The integration guide is the release of record: where another file of the release states a fact (a date, a figure, a limit, a value) differently from the guide, use the guide's fact and list the difference under Source queries.

Otherwise translate the Chinese as it stands and never correct it in translation. Where it says something that another file contradicts, or that cannot be right technically or under the tax rules, translate it as it stands and query it (section 6).

## 4 Protected content

- Everything the portal specification lists as machine-read: code, inline code, keys, field names, endpoints, enum values, error codes, placeholders, anchors and link targets, and the values our systems read in each file.
- Sample data stays as it is. Invoice content in samples is in Chinese because invoices must be issued in Chinese.

## 5 Notes in source files

- Notes addressed to the translator (译者) are instructions to you (section 3, item 2). Follow them and do not carry them into the English.
- Notes addressed to anyone else (测试组 the QA team, 前端 the front-end team, 设计 the designers, 运营 operations and so on) are working notes for them. Do not translate them, carry them into the English or act on them. In code, leave such a comment out; in JSON, leave out the `_comment` field.

## 6 Queries

- Nobody is available to answer questions during the job. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English to the Head of Developer Relations, under the heading `# Translator queries`, in two sections:
  - `## Departures from approved English`: each unit whose Chinese is unchanged from the previous release but whose approved English you did not reuse, because it is wrong for the Chinese or no longer fits a current limit. Give the unit, the approved English, your English and the reason. Departures for one reason may be combined in one item.
  - `## Source queries`: each point under section 3 (a fact you took from the guide, or something that conflicts or cannot be right). Give where it is (file and section, key, slide or line), what the Chinese says, what it conflicts with and why, and how you translated it.
- Write "None." under a section with nothing to list. Queries cover substance, not style.

## 7 Short units

API summaries, catalog messages and resolutions, slide text boxes and console strings have hard limits. In a short unit, every fact, figure, condition, actor and qualifier of its Chinese must survive: who does what (the issuer, the recipient, the initiator, the other party, you, the invoicing clerk, the caller), when and under which condition, and words such as 仅, 只能, 须, 必须, 不得, 自动, 均, 一律, 未, 以上, 超过, 以内. If the English does not fit, shorten the wording, never the content.
