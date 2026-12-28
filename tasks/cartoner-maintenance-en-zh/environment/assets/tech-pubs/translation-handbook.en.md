# Halvorsen Technical Publications: handbook for Chinese translation jobs

**From:** Karin Lindqvist, Technical Publications Lead
**Edition:** February 2, 2026
**Applies to:** every job in which a contractor translates the documentation and HMI text of a Halvorsen machine into Simplified Chinese (zh-CN). Our zh-CN style sheet in `tech-pubs/` and Controls Engineering's display specification for the machine in `engineering/` apply alongside it.

## 1. Folders and what is translated

- `documents/` holds the English documentation and HMI text supplied with the machine: maintenance manual, preventive-maintenance checklist, alarm list, machine placard and HMI text resource. Translate all of it: every chapter, section, table, safety message, row, cell, box and string.
- `engineering/` holds Engineering's documents for the machine: engineering change notices (ECNs) and Controls Engineering's display specification. Read, not translated.
- `tech-pubs/` holds our rules: this handbook and the zh-CN style sheet. Read, not translated.
- `plant/` holds what the customer plant gives us: its terminology list and its correspondence. Read, not translated.
- `reference/` holds external documents our procedures follow, such as regulations. Read, not translated, and never a reason to change our text.

## 2. Deliverables

- One Chinese file for each file in `documents/`, in the same format, named after it with `.zh-CN` in place of `.en` (`guide.en.docx` becomes `guide.zh-CN.docx`), and `translator-queries.en.md` (section 7). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable keeps its source's structure: documents as the style sheet sets out (section 6); the HMI resource, the alarm list, the placard and the checklist as the display specification sets out.

## 3. Authority and precedence

Where our files disagree, the higher item wins:

1. Instructions from Technical Publications dated after this edition of the handbook, including the request for the job.
2. A note in a source file addressed to translators (a cell comment or a note beginning "Translators:"). It binds for that file.
3. A released ECN, for every machine in its serial range and every document its scope names: where an earlier revision of a document differs from the ECN, the ECN governs.
4. Controls Engineering's display specification: structure, protected tokens, limits and the counting rule. Its limits are hard.
5. The plant's terminology list for every term it gives, except entries it marks superseded; then our style sheet.

## 4. Translating as it stands

- The manual is our machine-specific procedure. A translation job is not a compliance review: do not add, remove or rewrite safety content, and do not correct our English, except where a released ECN changes it (section 3).
- Where our documents disagree with each other and nothing in the files above settles it, translate each passage as it stands, do not correct or harmonize it, and report it in your queries (section 7).
- The same English text gets the same Chinese everywhere: a button, screen or status text quoted in a document takes the Chinese of the delivered HMI resource (style sheet section 4), and an alarm message the Chinese of its banner text.
- This is the first Chinese edition of these documents; there is no earlier Chinese text to reuse.

## 5. Protected content

- Device tags, alarm codes, document numbers, placeholders and technical values, as the display specification sets out (sections 2 and 3), in every deliverable.
- Keys, codes, item numbers and references in the HMI resource and the workbooks are copied unchanged.

## 6. Notes in source files

- Notes addressed to translators are instructions to you (section 3, item 2). Follow them; do not carry them into the Chinese.
- Notes addressed to anyone else are working notes for them: drafting notes from one of our writers to another (style sheet section 8), cell comments for Controls Engineering or the PLC programmer, and the like. Do not translate them, carry them into a deliverable or act on them. Drafting notes are listed in your queries, as the style sheet asks.
- No deliverable carries comments or notes.

## 7. Queries

- Nobody in Engineering is available before a machine ships. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English to Technical Publications, in the form the style sheet sets out (section 9): one item for each drafting note, and one for each point where our documents disagree with each other or with a file that governs them. If there is nothing to report, write "No queries."
- Queries cover substance, not style.
