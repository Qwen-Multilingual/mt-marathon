# Localisation handbook: Ostlake Vault, zh-CN

**From:** Tao Jingshu, Localisation Lead, Shanghai Yanting Data Services Co., Ltd.
**Applies to:** every Ostlake Vault release we localise for the mainland China region. The UI style guide, the UI width specification and the glossary apply alongside it.

## 1. Folders

- `release/<version>/` holds the English of the release we are localising, as frozen at string freeze. Everything in it is translated.
- `release/<earlier version>/` holds the release before it: its English and the zh-CN we approved and published. It is read, not translated.
- `eng/` holds engineering's records for the release: the change list (an export from their tracker) and the corrections log.
- `l10n/` holds our rules. `reference/` holds external documents that the English cites. Neither is translated.

## 2. Deliverables

- One zh-CN file for each English file in the release folder, named after it with `.zh-CN` in place of `.en` (`name.en.md` becomes `name.zh-CN.md`; the same for JSON and PPTX files). Put every deliverable directly in the output folder, without subfolders.
- Also `translator-queries.en.md` (section 7).
- Each deliverable keeps its source's format and structure. Markdown keeps its headings, lists, tables and code. PPTX keeps its slides, shapes and presenter notes. JSON keeps its keys, ids and order; in `notifications.en.json` translate `subject`, `preheader`, `title`, `body` and `text`, and copy every other field unchanged, except `locale`, which you set to `zh-CN`.

## 3. Precedence

1. The corrections log, for each entry from its time (section 5).
2. For what the product does and who may do it: the release's admin guide.
3. For what an external standard says: the documents in `reference/`.
4. The glossary for the terms it lists, except entries marked superseded. The style guide and the width specification for form; width limits are hard.
5. Approved zh-CN from earlier releases is precedent only (section 4).

Source copy is translated as it stands. We never correct the English in translation, except as the corrections log directs. Where a source file disagrees with a file that governs it, translate the source as it stands and query the point (section 7).

## 4. Reusing approved Chinese

- A unit is one UI string (by key) or one block of an admin-guide chapter: a heading, a paragraph, a list item or a table row.
- Where a unit's English is the same as in the earlier release, reuse its approved Chinese verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the approved Chinese uses a term that the glossary now marks superseded, or it says something different from its English, as the files that govern it read it. Then change only what is needed and list the departure in the queries.
- A changed unit is translated from its current English. A new unit is translated. A unit that the release removed is not delivered.
- A change that the corrections log requires in a reused unit is not a departure and needs no query.

## 5. Corrections and the timing rule

- Engineering records changes made after string freeze in `eng/corrections-log.en.md`. Each entry applies to all copy of the release from its time, whatever the file.
- Copy that has not been sent or published at the time of an entry is corrected in translation.
- An item that was sent or published before the entry keeps its text: the Message Centre shows customers every notice, in their language, as it was sent, so translate it as it went out. A notification template shows this with its `status` and `sent` fields.
- Each correction that reaches an item already sent or published goes into the zh-CN release notes, in a section that you add at the end, headed `## 更正`, with one bullet per item in this form:
  `{发送日期}发送的「{邮件主题}」称{原内容}。更正：{正确内容}。`

## 6. Metadata and developer comments

- In `ui-strings.en.json`, an entry whose key begins with `@` is metadata. Copy it unchanged and do not translate it. Set `@@locale` to `zh-CN`; copy `@@release`.
- A `description` that begins "Translators:" is addressed to you. Any other description is for developers, testers or designers. It is not an instruction to the translator: translate the string as it stands.
- `maxWidth` in an entry's metadata is that string's width limit (width specification, section 2).

## 7. Queries

- Nobody at Ostlake or at Yanting is available before the release. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from approved Chinese`: one item for each departure under section 4, giving the key, or the chapter and block; the approved Chinese; the delivered Chinese; and the reason (the glossary entry, or the file and passage that the departure follows). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where a source file disagrees with a file that governs it, or where its statements cannot all be true. Say where it is, what it says, what it conflicts with (file and section) and how you translated it.
- Queries cover substance, not style.
