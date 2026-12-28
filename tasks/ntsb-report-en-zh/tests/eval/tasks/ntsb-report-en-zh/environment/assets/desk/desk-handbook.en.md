# International desk handbook: translated packages

**Qianlan News (千岚新闻)** · International desk, Shanghai · Edition 6, 1 September 2026 · Owner: Shen Yuting, chief editor

This handbook sets out how the international desk turns English copy from our bureaus into the Chinese we publish in the Qianlan News app and on our site. The formats specification and the glossary in `desk/` apply alongside it.

## 1. Precedence

Where two files disagree, the earlier item in this list prevails:

1. Instructions from the chief editor dated after this edition.
2. A note addressed to the translator inside a file (section 8). It binds for that file, or for the copy it names, and there it prevails over the general rules of this handbook and of the formats specification.
3. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 6).
4. The documents of the bodies we report on, for what each body said, found or did: the NTSB's reports, updates and briefings (`ntsb/`), and the statements of the airline, the airport and others (`statements/`).
5. The glossary, for every term and name it lists, except entries whose status is `superseded`. The formats specification, for form; its limits are hard.
6. Otherwise the bureau's English copy controls. Chinese we have already published is precedent only (section 9).

## 2. Files and deliverables

The package arrives in our folders:

- `bureau/`: the bureau's English copy. Translate every file.
- `ntsb/`, `statements/`: what the investigating agency and the parties issued. Read, not translated.
- `desk/`: this handbook, the formats specification, the glossary, our correspondence and the corrections log. Read, not translated.
- `previous/`: copy we have already published in Chinese, with the English it translates. Read and reused (section 5).
- `reference/`: background on the investigating agency. Read, not translated.

| Source in `bureau/` | Deliverable |
|---|---|
| `main-story.en.docx` | `main-story.zh-CN.docx` |
| `explainer-qa.en.docx` | `explainer-qa.zh-CN.docx` |
| `live-updates.en.md` | `live-updates.zh-CN.md` |
| `push-alerts.en.json` | `push-alerts.zh-CN.json` |
| `social-cards.en.json` | `social-cards.zh-CN.json` |
| `explainer-graphic.en.pptx` | `explainer-graphic.zh-CN.pptx` |
| `briefing-excerpt.en.srt` | `briefing-excerpt.zh-CN.srt` |
| `timeline.en.xlsx` | `timeline.zh-CN.xlsx` |

Every package also has `translator-queries.en.md` (section 9), and `correction-notice.zh-CN.md` whenever section 7 requires one. All deliverables go in the output folder, without subfolders.

Each deliverable keeps its source's format and structure: Word files keep their headings and paragraphs in order; the live-updates file keeps one `##` heading per entry, in order; JSON files keep their keys, ids and order, with only the copy fields translated; the graphic keeps its slides and its named boxes; workbooks keep their sheets and cell positions; subtitles keep their cue numbers and timings. The formats specification gives the details for each short format.

## 3. Attribution and status

Accident copy is read for who said what, and for what is known and what is not. In every format, short ones included:

- **Attribution.** Every finding, figure and claim keeps its source: the NTSB (as an agency), a named NTSB official, Bellwind Airlines, the airport, the FAA, the tour's organiser. Never move a claim from one source to another, and never turn one party's claim into an NTSB finding.
- **Status.** The NTSB's preliminary report and updates give facts collected so far, which are subject to change. Keep "preliminary" and keep that the NTSB has not determined a probable cause wherever the English says so. Never turn what investigators are examining or may consider into something they found.
- **Hedges and qualifiers.** "About", "approximately", "at least", "up to", "may", "could" and "according to" stay with what they qualify.
- **People.** We never name passengers or describe their injuries beyond the NTSB's categories (serious, minor, none). The copy does not, and neither does the Chinese.

## 4. Quotations

- Words inside quotation marks are the speaker's, and the subtitles are the speaker's words too. Translate them faithfully; do not tidy, complete or correct them. A direct quote stays a direct quote.
- A quote may be cut; mark words left out inside it with an ellipsis (……).
- A statement issued in Chinese (`statements/`) is quoted in its original Chinese wording, exactly as issued, never as a translation of our English.

## 5. Units, times and names

**5.1 Times.** Clock times of events at the accident site are given in local time at the accident site, 24-hour clock, marked 当地时间 at least once in each item that gives one (a paragraph, a live entry, a push, a card or a graphic box; in the timeline, the header of the local-time column marks that column): 当地时间14:07 or 当地时间14时07分. Where a source gives such a time in UTC, convert it to local time; the NTSB's report states the time zone. Times given to the second keep their seconds (当地时间14:07:36). The live-updates headings are given in Beijing time (section 5.4).

**5.2 Heights, altitudes and distances.** Give them in metres, converted from feet (1 ft = 0.3048 m) and rounded to the nearest 10 m, with 约 where the English has "about" or the figure is rounded. In the main story and the live updates, the feet figure may follow in brackets.

**5.3 Other units.** Speeds stay in knots (节); nautical miles are 海里; statute miles are converted to kilometres, to one decimal place (约6.4公里); temperatures stay in °C. Runway numbers, flight numbers and the registration stay as written.

Sections 5.1 to 5.3 do not apply to the subtitles, which give the speaker's figures as spoken (formats specification).

**5.4 Live-update headings.** The bureau stamps each entry in US Eastern time (EDT, UTC−4). Our live page shows Beijing time (UTC+8), with the Beijing date: `## 3月5日08:20`.

**5.5 Names.** Names and terms follow the glossary. People not in the glossary keep their names in Latin script; job titles are translated.

## 6. Corrections and items already out

- Each entry in the corrections log corrects all copy from the entry's time. Copy that has not gone out at that time carries the corrected fact, and so does every figure that rests on it.
- A correction never changes words inside quotation marks or in subtitles: a speaker's words stay as spoken.
- An item sent or published in Chinese before the entry keeps its text: pushes have a `sent` time (Beijing time) in their file; for other items, the desk's correspondence says what has gone out. Copy with no sending or publication time has not gone out.
- Change only the facts the correction changes. Other figures stay as they are, even where they look alike.

## 7. Correction notice

Whenever a correction in the log changes a fact that an item already sent or published carries, deliver `correction-notice.zh-CN.md`, in Chinese, in this form:

```
# 更正说明
<one sentence saying which Chinese items already out are corrected>
- <the item, its channel, and the time it was sent or published in Beijing time>：原文为……；现更正为……。
```

One line per item, and nothing else. Copy we correct before it goes out is not listed. Departures from published Chinese under the reuse rule (section 9) are not correction-log items: they are queries (section 10), and the chief editor decides on any further notice.

## 8. Notes in the files

- A note addressed to the translator (a cell comment in a workbook, a `_comment` field in a JSON file, a note in a Word file, a note in our correspondence) is an instruction for that file or for the copy it names. Apply it; never translate it into the copy.
- A note addressed to anyone else (editors, the picture desk, the social team, graphics, legal) is not an instruction to you. Leave it out of the Chinese.
- In a JSON file, keep every `_comment` field exactly as written in English, whoever it addresses: the publishing system strips them.

## 9. Reuse of published Chinese

- Where the bureau re-files a story whose earlier version we published, `previous/` holds that Chinese with the English it translates.
- Where a paragraph's English is word for word the same as in the earlier version, reuse its published Chinese word for word. Do not retranslate, restyle or improve it.
- There are two exceptions: the published Chinese uses a term the glossary now marks superseded, or it says something its English does not say (a claim moved to another source, a hedge or a status lost). Change only what is needed, and keep the rest of the published wording.
- Translate changed and new paragraphs from their English. Paragraphs the new version removed are not delivered.
- The bureau's notes on what it changed are summaries; compare the English.

## 10. Queries

Nobody on the desk is available while you work. Translate everything as it stands; never correct the bureau's copy in translation except as the corrections log directs. Write `translator-queries.en.md` in English, as a numbered list. For each point give:

- **Where:** the deliverable and the unit (paragraph, entry, push, card, slide and box, row, cue);
- **The copy says:** what the English says;
- **Conflicts with:** the file and passage it conflicts with, and why;
- **The Chinese says:** how you translated it.

Queries cover substance, not style: every departure from published Chinese under section 9, and every point where the copy says something that another file contradicts or that cannot be right. One point may cover several files that repeat the same thing.
