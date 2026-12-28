# Translation handbook: Chinese versions for tenants

Kelderby Lettings Ltd · Lettings · Edition 3 · 2 November 2026 · Owner: Lettings Manager

This handbook sets out how we produce the Chinese versions of what we give our tenants from mainland China. It applies to every translator who works for us. Read it with the style sheet, the glossary and the digital channels specification in `client/`.

## 1. Folders and what is translated

| Folder | Contents | Translated |
|---|---|---|
| `source/` | The English documents, video subtitles and WeChat texts for the tenants | Every file (1.1) |
| `client/` | This handbook, the style sheet, the glossary, the digital channels specification, the corrections log, the WeChat send log, change notes and correspondence | No |
| `reference/` | Legislation extracts, and the landlord's current gas safety record for the house | No: reference |
| `previous/` | Earlier documents and their approved Chinese | No: precedent (section 4) |

The landlord has the gas appliances checked every year. Each new tenant gets a copy of the latest gas safety record before they move in.

### 1.1 Source files and deliverables

| Source | Deliverable |
|---|---|
| `source/tenancy-agreement.en.docx` | `tenancy-agreement.zh-CN.docx` |
| `source/tenant-guide.en.docx` | `tenant-guide.zh-CN.docx` |
| `source/faq-v2.en.md` | `faq.zh-CN.md` |
| `source/move-in-briefing.en.srt` | `move-in-briefing.zh-CN.srt` |
| `source/key-facts-card.en.json` | `key-facts-card.zh-CN.json` |
| `source/wechat-reminders.en.json` | `wechat-reminders.zh-CN.json` |
| Section 7 | `correction-sms.zh-CN.txt` |
| Section 9 | `translator-queries.en.md` |

Each deliverable is a complete Chinese version of its source: every heading, paragraph, list item, table, cue, field and message, in the same order and the same structure. The FAQ is published as a WeChat article: deliver it as Markdown with the same headings as the English.

## 2. Precedence

1. Instructions from me dated after this edition prevail over it.
2. The corrections log (`client/corrections-log.en.md`). The latest entry on a point governs; section 6 sets out where entries apply.
3. The English source you are translating, for everything the corrections log does not change. The English tenancy agreement is the only binding version of the tenancy.
4. The glossary (`client/lettings-glossary.csv`) for the terms it lists, never using an entry marked superseded; the style sheet for language and form; the digital channels specification for limited fields.
5. Approved Chinese in `previous/`, for unchanged text (section 4).

Notes addressed to the translator bind for what they concern and prevail over this handbook's general rules and over the style sheet (section 8).

The regulations and the GOV.UK guidance govern what is said about the law. Where our own text (the FAQ, the video, the card, a reminder, an email) says something different from the agreement, from the guidance or from the facts as they stand, translate our text as it stands and raise a query (section 9). Do not correct it yourself, and do not add notes or warnings to what the tenants read.

## 3. The tenancy agreement and the guide

- The agreement and the statements in it read as formal Chinese legal text. Keep the agreement's numbering of parts, clauses, paragraphs and schedules exactly.
- The guide reproduces GOV.UK guidance. Translate the extracts in full and faithfully, with their headings and lists; they are the government's words, so do not shorten, adapt or correct them against our own documents. Keep the guide's statement of where the extracts come from and the Open Government Licence line, translated.

## 4. Reusing approved Chinese

- `previous/` holds the approved Chinese of version 1 of the FAQ, which is live on our WeChat account, with the English it translates, and the approved Chinese of our 2024 assured shorthold tenancy template.
- FAQ. Where a heading, question or answer of version 2 is word for word the same as in version 1, reuse its approved Chinese unchanged. A heading, question or answer whose English has changed, however slightly, is translated from the new English. Anything removed from the English is removed from the Chinese. Change notes are summaries: where a change note and the English differ, the English governs.
- Departures. Do not reuse approved Chinese where (a) it uses a term the glossary now marks superseded, (b) it does not say what its English says, or (c) the corrections log has changed a fact in it. Make the smallest change that fixes the point and keep the rest of the approved wording. List each departure under (a) or (b) in the queries.
- The 2024 template. Its tenancy type no longer exists in England. Its approved Chinese may be reused only where the current English says the same thing and the Chinese is still correct; check every reused sentence against the current English.

## 5. The video

The move-in video is edited and locked: Megan's audio cannot be re-recorded. The subtitles follow what she says, cue by cue, as the digital channels specification sets out. Where her audio carries a fact the corrections log has since changed, the subtitles keep what she says, and the correction SMS (section 7) covers it.

## 6. Corrections and timing

- A corrections-log entry applies to every item that carries the corrected fact, wherever it appears, unless the item has already been sent, and except for the video's audio (section 5).
- A WeChat reminder counts as sent only when the send log (`client/wechat-send-log.csv`) shows its status as `sent`. Approved or scheduled is not sent.
- A reminder already sent keeps its text. Its Chinese is filed in our message archive as the record of what was sent, so it follows the English as sent, uncorrected.
- Everything else is corrected: the documents, the FAQ, the card and every reminder not yet sent.
- Change only the fact a correction changes. Other numbers, dates and names stay as they are, even where they look alike.

## 7. Correction SMS

When a corrections-log entry changes a fact that tenants have already received in a sent reminder, or that the video's audio carries, we text the tenants a correction. Write it in Chinese, as `correction-sms.zh-CN.txt`: one SMS per line, no blank lines, each within the SMS limit in the digital channels specification and beginning with our registered signature 【Kelderby】. Cover each such item, and nothing else: for a reminder, the date it was sent; for the video, that it is the move-in video. Say what it said and give the correct fact. Several items may share one SMS. Use no more than three SMS.

## 8. Notes in the files

- Notes addressed to the translator, wherever they appear in a file, bind for what they concern and prevail over the general rules for it. Follow them; do not copy them into the deliverable.
- Notes addressed to anyone else are not carried to the tenants. In a JSON file, copy such a note unchanged, in English, in the same place, because the people it is for work from the Chinese file too. In a document, leave it out.

## 9. Queries

Write `translator-queries.en.md` in English for me, one numbered item per point. Each item gives where the point is (file and clause, section, question, cue, field or reminder), what conflicts with what (cite both sources), what the Chinese now says, and what you need me to confirm. Raise a query for:

- each departure from approved Chinese under section 4 (a) or (b);
- each point where our text says something different from another source, from the regulations or the guidance, or from the facts as they stand.

Nobody here is available during the job; do not hold the files back for answers.
