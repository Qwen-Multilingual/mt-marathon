# Chinese edition handbook

**The Alderford Courier** · Chinese edition · Edition 3 · 9 March 2026 · Owner: Nadia Rowe, managing editor

This handbook says how the Chinese edition of the Courier is produced: which files you translate, which files govern them, and what you hand back. The style sheet, the names and terms sheet and the formats specification apply alongside it.

## 1. Folders

| Folder | Contents | Translated |
|---|---|---|
| `edition/print/` | Print and web pieces in English, as filed | Every file |
| `edition/films/` | Subtitles of our films, in English, as locked | Every file |
| `edition/digital/` | Text alerts, app pushes and WeChat drafts, in English | Every file |
| `desk/` | This handbook, the style sheet, the names and terms sheet, the formats specification, the corrections log, the text-alert send log and our correspondence with you | No |
| `reference/` | Chinese we have already published, with the English it translates; documents from other bodies; the desk's research copies | No |

## 2. Deliverables

- One Chinese file for each English file in `edition/`, named after it with `.zh-CN` in place of `.en` (`name.en.docx` becomes `name.zh-CN.docx`; the same for SRT, JSON and Markdown files).
- Also `translator-queries.en.md` (section 9).
- Put every deliverable directly in the output folder, without subfolders.
- Each deliverable is a complete Chinese version of its source, in the source's format and layout: every heading, paragraph, list item, table row and cell, caption, cue, alert and push, in the same order. For the short formats, the formats specification gives the file shape.
- The Chinese is Simplified Chinese for mainland readers, with full-width punctuation, written to the style sheet.

## 3. Precedence

1. Instructions from the managing editor dated after this edition prevail over it.
2. The corrections log, each entry from its time (section 5).
3. A note addressed to the translator inside a file (section 8) binds for that file and prevails over this handbook's general rules for it.
4. The names and terms sheet, for every name and term it lists, except entries marked superseded.
5. The style sheet and the formats specification, for form. Limits are hard.
6. Otherwise the English copy controls. Chinese we have already published is precedent only (section 4).

Copy is translated as it stands. We never correct the English in translation, except as the corrections log directs. Where a file says something that another file contradicts, or its statements cannot all be true, translate it as it stands and raise a query (section 9). Documents from other bodies in `reference/` are background: they are not copy and they do not overrule it.

## 4. Reusing published Chinese

- Where we re-issue a piece whose earlier version we published in Chinese, `reference/` holds that Chinese with the English it translates.
- A unit is one block of a piece: the headline, the standfirst, the byline, a heading, a paragraph, a list item, a table row, a caption.
- Where a unit's English is word for word the same as in the earlier version, reuse its published Chinese verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published Chinese uses a term that the names and terms sheet now marks superseded, or it says something different from its English, as the files that govern it read it. Then change only what is needed, keep the rest of the published wording, and list the departure in the queries.
- A changed unit is translated from its current English. A new unit is translated. A unit that the new version removed is not delivered.
- Quotes already published in our Chinese pieces follow the style sheet ("Quotes").

## 5. Corrections and the timing rule

- The corrections log records corrections approved after copy was filed. Each entry applies to all copy, in every piece and format, from its time.
- Copy that has not been sent or published at the time of an entry is corrected in translation, and so is every figure or comparison that rests on the corrected fact.
- An item that was sent or published in Chinese before an entry keeps its text. Our text-alert archive holds every Chinese alert as it went out, and the series file is that archive: carry a sent alert in it exactly as it was sent. The correction alerts in the series tell readers what has changed.
- An alert counts as sent in Chinese only when the send log (`desk/text-alert-send-log.csv`) shows its Chinese as sent. The `sent` field of the English series file records the English send, not the Chinese one.
- Change only the facts a correction changes. Other times, figures and names stay as they are, even where they look alike.

## 6. Short formats

The formats specification sets the limits and the counting rule for the text alerts, the app pushes, the WeChat title and digest, and the flood card. In those formats:

- **Sender.** A text alert keeps its sender as the English gives it. A push names no sender at the start: the app prints "Alderford Courier" above every push. Where a push relays another body's words, attribute them within the text.
- **Clock times.** Either the period of day with a short time (晚8:50, 凌晨2:05) or the 24-hour clock (20:50, 02:05).
- **Links and numbers.** Keep every link and telephone number exactly as in the English.
- **Facts.** Condense the words, never the facts: every name, place, date, time, number and qualifier, every condition, every instruction and every actor survives.

## 7. Subtitles

The style sheet's subtitle rules apply to both films. Cue numbers and timings are locked.

## 8. Notes in the files

- A note addressed to the translator (a comment in a Word file, a `_comment` field in a JSON file, a note in the names and terms sheet, a comment in a Markdown draft, a note in our correspondence) is an instruction for that file. Apply it; do not translate it or carry it into the Chinese.
- A note addressed to anyone else (the subs, the picture desk, the digital desk, legal) is not part of the copy and not an instruction to you. Leave it out of the Chinese.

## 9. Queries

Nobody on the desk is available while you work. Translate everything; never leave a unit untranslated or hold a file back for an answer. Write `translator-queries.en.md` in English, with two sections:

- `## Departures from published Chinese`: one item for each departure under section 4, giving the piece and the unit, the published Chinese, the Chinese you delivered and the reason (the sheet entry, or the file and passage the departure follows). One item may cover several units that depart for the same reason.
- `## Source queries`: one item for each point where a file says something another file contradicts, or something that cannot be right. Say where it is, what it says, what it conflicts with (file and passage), and how you translated it.

Queries cover substance, not style.
