# China channel specification: 2027 entry campaign

**From:** International Recruitment and Marketing, Marlstone University. Version 3, 20 October 2026.
**Applies to:** the Chinese copy for the 2027-entry China campaign. The voice guide and the claims register apply in full inside every limit.

## 1. Files

| English file | Chinese deliverable |
|---|---|
| `campaign/2027-china-copy-deck.en.docx` | `copy-deck.zh-CN.docx` |
| `courses/*.en.md` (four pages) | `course-pages.zh-CN.md` |
| `wechat/article-drafts.en.md` | `wechat-articles.zh-CN.md` |
| `ads/baidu-ads-2027.en.xlsx` | `ad-copy.zh-CN.xlsx` |
| `fees/scholarships-and-fees-2027.en.xlsx` | `scholarships.zh-CN.xlsx` |
| `agents/agent-briefing-2027.en.pptx` | `agent-deck.zh-CN.pptx` |
| `webinar/admissions-webinar-2026-10-21.en.md` | `webinar-summary.zh-CN.md` |
| `film/student-story-yuqi.en.srt` | `testimonial-film.zh-CN.srt` |

Queries go in `translator-queries.en.md` (voice guide 14). Legal and Compliance's instructions of 29 October add `claims-change-note.zh-CN.md`. All files go in one folder, without subfolders.

## 2. How we count

Each limit is counted the way the system that shows the text counts it.

**WeChat.** Our publishing tool posts articles through WeChat's draft interface, which takes a title of at most 32 characters and a digest of at most 120. Every character counts 1, whatever it is: a Chinese character, a letter, a digit, a punctuation mark or a space.

**Baidu.** Baidu counts a half-width letter, digit, symbol or space as 1 character, and a Chinese character or any full-width character (including full-width punctuation) as 2. A search ad has a title of at most 50 characters and two description lines of at most 80 each. A feed ad has a title of at most 60 characters and a brand name of at most 16.

**Our templates and subtitles** (deck boxes, mobile cards, subtitles). A Latin letter, a digit, an ASCII punctuation mark or symbol (such as % and /) and a space count ½. Every other character counts 1: a Chinese character, a full-width punctuation mark, and symbols such as £, ·, – and °. Line breaks are not counted.

*Example:* `首年减免3000英镑` counts 首年减免 (4) + `3000` (2) + 英镑 (2) = 8.

## 3. Course pages

`course-pages.zh-CN.md` holds the four pages in the order BEng, MEng, MSc Data Science, MSc International Business Management. Each page starts with a `# ` heading and keeps its English page's `## ` headings, paragraphs, lists and the Key facts table, in the same order. The front matter at the top of each English file is for our web team; leave it out.

## 4. WeChat articles

`wechat-articles.zh-CN.md` keeps one section per article, starting `## A1` to `## A5` (the rest of the heading may be translated), with the labels **Title:**, **Digest:** and **Body:** in English, each followed by the Chinese. The lines above `## A1` are for us; leave them out.

| Field | Limit |
|---|---|
| Title | 32 characters |
| Digest | 120 characters |
| Body | none |

## 5. Baidu ads

`ad-copy.zh-CN.xlsx` keeps the English workbook's sheets, rows and columns. The Chinese goes in the Chinese column of each row; the other columns stay as they are.

| Sheet | Field | Limit |
|---|---|---|
| Search | Title | 50 |
| Search | Description 1, Description 2 | 80 each |
| Feed | Title | 60 |
| Feed | Brand name | 16 |

A field over its limit is rejected when the account manager uploads it.

## 6. Scholarship and fees workbook

`scholarships.zh-CN.xlsx` keeps the English workbook's sheets, rows and columns, with the IDs unchanged and every other text cell in Chinese. The Mobile card column is the line on the microsite's scholarship card: at most 30 per card.

## 7. Agent briefing deck

`agent-deck.zh-CN.pptx` uses our deck template unchanged: the same slides in the same order, each with the same named boxes (Title, Body, Footnote) and its presenter notes. Text does not shrink to fit, so each box has a limit: a Title at most 18; each paragraph of a Body at most 30 (a Body keeps as many paragraphs as the English); a Footnote at most 64. Presenter notes have no limit. Do not add, merge, split or rename boxes, and do not move text between boxes or into the notes.

## 8. Webinar summary

`webinar-summary.zh-CN.md` is the follow-up we send to everyone who registered for the 21 October webinar, and post on WeChat. Write it in Chinese prose, not as a transcript: a `# ` title, then one `## ` section for each of the transcript's six segments, in order, each heading starting with the segment number. Keep every answer the panel gave, with its figures, dates, conditions and hedges. Name our speakers with their role. Leave out greetings, technical chat, and the names of people who asked questions.

## 9. Student film subtitles

`testimonial-film.zh-CN.srt` keeps every cue of the English file, with its number, start and end. The file carries Yuqi's voice and the film's on-screen supers; a super is a cue like any other. Our subtitle rules follow the major streaming services' Simplified Chinese guides:

- at most two lines per cue and 16 per line;
- at most 9 per second of the cue's duration, counting the whole cue (a 2.0-second cue holds at most 18);
- no commas or full stops: use a space where the line needs a pause; question and exclamation marks, quotation marks, 、 between list items and the middle dot may be used;
- a sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.

## 10. Copy deck

`copy-deck.zh-CN.docx` keeps the copy deck's title block, headings, paragraphs and tables in the same order, one Chinese paragraph for each English one. A sentence that the claims register or Legal and Compliance rules out is left out of its paragraph.
