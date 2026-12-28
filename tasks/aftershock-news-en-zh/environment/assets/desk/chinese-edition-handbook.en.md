# Chinese edition handbook: translated news packages

**Huaying Daily (华滢日报)** · Chinese edition desk, Calvera Bay · Edition 4, 15 September 2026 · Owner: Qi Jiahe, Chinese edition editor

This handbook sets out how our English newsroom's copy becomes the Chinese we publish in the Huaying app, on our site, in pushes, on our social accounts, in the evening newsletter and on our videos. The formats specification and the glossary in `desk/` apply alongside it.

## 1. Readers and language

Our readers are Chinese-speaking residents of the Calvera Bay area, many of whom read little English. They use our Chinese to decide what to do: whether to go back into a building, where to go for help, whom to call. Write Simplified Chinese for US-resident readers:

- **Dates** as 10月27日, with the weekday in brackets where the English gives it: 10月27日（周二）. Add the year only where the English gives it.
- **Clock times** on the 12-hour clock with 上午 / 中午 / 下午 / 晚上 / 凌晨 (上午8:20, 下午4时, 晚上9:10), or on the 24-hour clock (8:20, 16:00); either, used consistently within a unit. Time zones: section 6.
- **Money** in US dollars as 2,750美元 (or 2750美元).
- **Distances** as the English gives them: miles stay miles (英里), kilometres stay kilometres (公里).
- **Places.** Neighbourhood names and street addresses stay in English as written, because readers look them up on maps. Named buildings and public bodies take the Chinese name the glossary gives.
- **People** keep their names in Latin script as written, with their titles translated: 署长Alex Moreno. Residents are named only as the English names them.
- **Phone numbers, web addresses and email addresses** are copied exactly.
- **Punctuation.** Full-width Chinese punctuation; Chinese quotation marks “ ” for quotations.

## 2. Files and deliverables

The package arrives in our folders:

| Folder | Contents | Translated |
|---|---|---|
| `newsroom/` | The newsroom's English copy for this package | Every file |
| `sources/` | What the bodies we report on issued, saved by the desk, and the reporters' notes | No: read for facts and attribution |
| `published/` | Chinese we have already published, with the English it translates and the newsroom's revision note | No: read and reused (section 9) |
| `desk/` | This handbook, the formats specification, the glossary, our correspondence and the corrections log | No |
| `reference/` | Background texts | No |

| Source in `newsroom/` | Deliverable |
|---|---|
| `main-story.en.docx` | `main-story.zh-CN.docx` |
| `explainer.en.docx` | `explainer.zh-CN.docx` |
| `push-alerts.en.json` | `push-alerts.zh-CN.json` |
| `social-cards.en.xlsx` | `social-cards.zh-CN.xlsx` |
| `live-blog.en.md` | `live-blog.zh-CN.md` |
| `newsletter.en.md` | `newsletter.zh-CN.md` |
| `press-briefing.en.srt` | `press-briefing.zh-CN.srt` |

Every package also has `translator-queries.en.md` (section 12), and `correction-note.zh-CN.md` whenever section 11 requires one. All deliverables go directly in the output folder, without subfolders.

Each deliverable keeps its source's format and structure. Word files keep their title, standfirst, byline, headings, paragraphs and block quotations in order, one Chinese paragraph for each English paragraph. The live blog keeps its front matter keys and one `##` entry per English entry, in order. The newsletter keeps its fields and slots in order. JSON keeps its keys and items in order; the workbook keeps its sheet and cell positions; subtitles keep their cue numbers and timings. The formats specification gives the details for each short format.

## 3. Precedence

Where two files disagree, the earlier item in this list prevails:

1. Instructions from the Chinese edition editor dated after this edition.
2. The corrections log (`desk/corrections-log.en.md`), each entry from its time (section 10).
3. A note addressed to the translator inside a source file (section 8). It binds for that file, and there it prevails over the general rules of this handbook and of the formats specification.
4. The documents of the bodies we report on (`sources/`), for what each body said, forecast, decided or did.
5. The glossary, for every term and name it lists, except entries whose status is `superseded`. The formats specification, for form; its limits are hard.
6. This handbook.
7. Otherwise the newsroom's English copy controls. Chinese we have already published is precedent only (section 9).

We translate our English as it stands. We never correct the newsroom's copy in translation, except as the corrections log directs.

## 4. Rendering rules

These rules apply in every unit of every deliverable, however short: a push title, a card field, a newsletter slot and a subtitle cue are held to them as much as a story paragraph. Where a limit makes a sentence hard to fit, shorten the wording, never the content.

**4.1 Modal mapping.** Obligations, permissions and possibilities keep their strength:

| English | Chinese |
|---|---|
| must, have to, required to | 必须 or 须 |
| must not, may not, do not (in a rule or an instruction) | 不得, or 不要 in advice to readers |
| should | 应 or 应当 |
| may, can (permission) | 可 or 可以 |
| need not, do not have to | 无需 or 不必 |
| may, might, could, can (possibility) | 可能 |
| will (a body's stated intention or commitment) | 将 or 会, as a statement of that body |

"Will not" in a body's stated commitment is that body's refusal: 不会 or 将不. Do not turn a requirement into advice, advice into a requirement, or a possibility into a certainty.

**4.2 Actors.** Where the English names who acts, decides, pays, inspects, posts or may enter, the Chinese names the same party: the USGS, the city's Office of Emergency Management, the Department of Building Inspection, Calvera Bay Power & Gas, the school district, owners, tenants, residents. Never move a duty, a permission or a statement from one party to another, and never drop a party where the sentence then reads as though someone else acts. In a unit addressed to the reader, "you" may be left implicit in Chinese where no other party could be read as acting; where another party could be read (the USGS, the city, the building department, the utility, an inspector…), name the party, and a party the English names is never left implicit. Where the English genuinely leaves open which of two parties is meant, either reading is acceptable.

**4.3 Hedges, scope and probabilities.** "About", "approximately", "estimated", "up to", "at least", "only", "all", "still", "already", "as of", "likely", "possible", "could", "may" and "expects" stay with what they qualify. A probability keeps three things wherever it appears: its figure, its magnitude threshold ("magnitude 3.5 or larger") and its time window ("in the next 3 days"). "At least one", "one or more" and "or larger" are part of the threshold. "Likely" is 很可能 or 可能性较大, never 将 or 会; "possible" is 有可能, never 会. Counts and statuses keep their "as of" time (截至……).

**4.4 Protected terms.** The glossary (`desk/glossary.csv`) gives the approved Chinese for every term and name it lists, with a status: `approved` terms bind in every unit, short units and quotations included; `superseded` terms must not be used. The glossary note says why an entry matters; where it gives a short form for short formats, that form is approved there.

**4.5 Attribution.** Every forecast, figure, decision and claim keeps its source. The aftershock forecast is the USGS's; building placards and evaluations are DBI's; shelters, the Local Assistance Center and housing assistance are the city's (OEM); gas and power are CBPG's; schools are the district's. A resident's account stays a resident's account. Never turn a rumour into a report, or a resident's claim into an official finding.

## 5. Quotations and subtitles

- Words inside quotation marks are the speaker's, and subtitles are the speakers' words too. Translate them faithfully, in the first person where the speaker speaks in the first person; do not tidy, complete or correct them. A direct quote stays a direct quote.
- The glossary binds inside quotations and subtitles: a speaker's "red tag" is the UNSAFE placard and is rendered as the glossary renders it.
- The explainer quotes the USGS forecast in block quotations. Translate each quoted passage in full and faithfully; it is the USGS's wording.

## 6. Times and time zones

- Clock times are given in Pacific time. Pacific daylight time (PDT, UTC−7) ended at 2:00 a.m. on Sunday, November 1, 2026; times from then on are Pacific standard time (PST, UTC−8).
- Mark the zone at least once in every unit that gives a clock time: 太平洋夏令时间 or 太平洋标准时间, or PDT / PST, after the time or before it. A unit is a paragraph of a Word file, a live-blog entry (its heading included), a push, a card, a newsletter slot, or the front-matter summary. Subtitles give times as spoken and need no zone.
- The USGS gives times in UTC. Inside a quoted USGS passage, keep the UTC time as the USGS gives it and add the Pacific time, with its date and zone, in brackets straight after it. Anywhere else, give the Pacific time only.

## 7. Placards, numbers and probabilities

- **Placards.** DBI's three placards are named as the glossary names them, every time, wherever the English uses the placard's name, its colour or newsroom slang ("red-tagged", "a red tag", "yellow-tagged", "green-tagged"): 被贴上「不安全」标牌, 「限制使用」标牌. The colour may follow in brackets (「不安全」（红色）). A colour alone, or any other name for a placard, is not acceptable: readers must match the Chinese to the words printed on the placard.
- **Probabilities.** Give a probability in the form the English gives it: "1 in 4" as 四分之一, "25%" as 25%, "1 in 50 (2%)" as 五十分之一（2%）.
- **Magnitudes** as 6.3级; "magnitude 3.5 or larger" as 3.5级或以上 (以上 alone is not enough), or as ≥3.5级 in pushes, cards and newsletter slots. Never call the magnitude the shaking, or the shaking the magnitude.

## 8. Notes in the files

- A note addressed to the translator (a cell comment in a workbook, a `_comment` field in a JSON file, a `translator_note` in front matter, a note in our correspondence) is an instruction for that file or for the copy it names. Apply it; never translate it into the copy.
- A note addressed to anyone else (editors, the photo desk, the push desk, the video team, the social team) is not an instruction to you. Neither translate it nor carry it into the deliverable, in any language.
- `_comment` fields and the live blog's `translator_note` are not delivered: the push gateway and our page builder reject keys they do not expect.

## 9. Reuse of published Chinese

- Where the newsroom re-files a story whose earlier version we published, `published/` holds that Chinese with the English it translates, and the newsroom's revision note.
- A unit is a paragraph (the headline, the standfirst and the byline are units too). Where a unit's English is word for word the same as in the earlier version, reuse its published Chinese word for word. Do not retranslate, restyle or improve it.
- There are three exceptions. The published Chinese uses a term the glossary now marks superseded; or it says something its English does not say (a hedge, a condition, an actor or a scope word lost or added); or the corrections log changes a fact in it. Change only what is needed, and keep the rest of the published wording.
- Translate changed and new units from their English. Units the new version removed are not delivered.
- The revision note is a summary; compare the English.

## 10. Corrections and items already out

- Each entry in the corrections log corrects all copy from the entry's time. Copy that has not gone out at that time carries the corrected fact, and so does every figure that rests on it.
- A correction never changes words inside quotation marks or in subtitles: a speaker's words stay as spoken.
- An item sent or published in Chinese before the entry keeps its text. Pushes have a `sent` time in their file and cards a Published time in their workbook; for other items, the corrections log and our correspondence say what has gone out. Copy with no sending or publication time has not gone out.
- Change only the facts the correction changes. Other figures stay as they are, even where they look alike.

## 11. Correction note

Whenever a correction in the log changes a fact that a Chinese item already sent or published carries, deliver `correction-note.zh-CN.md`, in Chinese, in this form:

```
# 更正说明
<one sentence saying which Chinese items already out are corrected>
- <the item, its channel, and the time it was sent or published, in Pacific time>：原文为……；现更正为……。
```

One line per item and per corrected fact, and nothing else. Copy we correct before it goes out is not listed. Departures from published Chinese under section 9 that the corrections log does not order are not listed: they are queries (section 12), and the editor decides on any further notice.

## 12. Queries

Nobody on the desk is available while you work. Translate everything as it stands. Write `translator-queries.en.md` in English, as a numbered list. For each point give:

- **Where:** the deliverable and the unit (paragraph, entry, push, card, slot, cue);
- **The copy says:** what the English says;
- **Conflicts with:** the file and passage it conflicts with, or the reason it cannot be right;
- **The Chinese says:** how you translated it.

Queries cover substance, not style: every departure from published Chinese under section 9, and every point where the copy says something that another file contradicts or that cannot be right. One point may cover several files that repeat the same thing.
