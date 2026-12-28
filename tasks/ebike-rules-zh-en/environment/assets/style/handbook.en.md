# Qichuan Evening Post English: translation handbook

**From:** Harriet Wilmcote, Chief Editor, Qichuan Evening Post English
**Edition:** 1 September 2026
**Applies to:** every job in which we translate the Chinese desk’s copy for the English app, site, newsletter and social channels. The glossary (`style/glossary.csv`) and the channel specification (`style/channel-spec.en.md`) apply alongside it.

## 1. Folders and what is translated

- `desk/` holds the Chinese desk’s copy for the package: the article, the reader explainer and the notice sidebar (DOCX), the push alerts (JSON), the social cards (XLSX), the newsletter items (Markdown) and the briefing video’s subtitles (SRT). Translate all of it.
- `sources/` holds what the bodies we report on issued (laws and regulations, notices, rules, statements) and our reporter’s notes. They are the record of what each body and each person said, decided, required and counted. They are read, not translated. Where the desk’s copy quotes or reproduces a passage from one of them, the passage is translated where it appears, as part of that copy.
- `published/` holds our earlier story in Chinese, the English we published from it, and the Chinese desk’s revision note on what today’s article carries over. Read, not translated.
- `style/` holds our rules and records: this handbook, the glossary, the channel specification, the email thread for the job and the Chinese desk’s corrections log.

## 2. Deliverables

- One English file for each file in `desk/`, named after it with `.en` in place of `.zh-CN` (`article.zh-CN.docx` becomes `article.en.docx`), plus `correction-note.en.md` (section 6) and `translator-queries.en.md` (section 8). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable keeps its source’s structure:
  - DOCX: one English paragraph for each Chinese paragraph, in the same order and with the same styles.
  - JSON: the same keys, items and order. Translate `title` and `body`; copy every other field unchanged, except `lang`, which you set to `en`.
  - XLSX: the same sheets, rows, columns and cells; translate the text cells; keep IDs, times, templates, limits and numbers as they are.
  - Markdown: the same front matter keys and values, except `lang` (`en`) and the text values the channel specification names; the same headings and order.
  - SRT: as the channel specification sets out.

## 3. Precedence

Where our files disagree, the higher item wins:

1. The corrections log, for each entry from its time (section 5).
2. Instructions from the chief editor of the English edition dated after this edition of the handbook. They prevail over this handbook and the channel specification.
3. Notes in a source file addressed to 英文部 (the English edition) or to the translator (译者), whether in the text, a `_comment` field, front matter or a cell comment (section 7).
4. The glossary for the terms it lists, except rows marked 停用 (superseded); this handbook; the channel specification. Its limits are hard.
5. English we have already published: precedent only (section 4).

We translate the Chinese copy as it stands. We never correct it in translation except as items 1 to 3 direct. Where the copy says something that a file in `sources/`, another file or established fact contradicts, or that cannot be right, translate the copy as it stands and query the point (section 8).

## 4. Reusing published English

- A unit is one paragraph of the article, the headline and the standfirst included.
- Where a unit’s Chinese is the same as in the earlier story in `published/`, reuse its published English verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published English uses a term the glossary now marks 停用, or it says something different from its Chinese as this handbook reads it (a condition, qualifier, status or actor lost or changed). Then change only what is needed and list the departure in the queries. A reused paragraph does not gain an actor, a source or any other wording its published English lacks unless one of these two exceptions requires it. A change the corrections log requires is not a departure.
- A changed unit is translated from its current Chinese, and a new unit is translated. The revision note in `published/` says what the desk carried over; compare the Chinese yourself.

## 5. Corrections and the timing rule

- The Chinese desk records corrections in `style/corrections-log.zh-CN.md`. Each entry applies to all desk copy, in Chinese and English, from its time, whatever the file. Files in `sources/` are never corrected by it.
- Push alerts and social cards go out in both editions at once: when the Chinese desk sends a push or publishes a card, our app sends or publishes it in English too, from your file. An item counts as sent or published from the time its `status` and `sent_at` or published time say it went out.
- Pushes and cards that went out before this job’s file arrived were sent in English from the file the translator delivered earlier in the day; your file replaces that file in the app’s archive, which readers see. So an item sent or published before an entry keeps its text: translate it as it stood when it went out, with the facts it carried then. This job’s style, glossary, channel and translator-note rules apply to them; only their facts stay as they were. Everything else (the article, the explainer, the notice sidebar, the newsletter, the video and every push or card not yet out) goes out with this job and is corrected.

## 6. Correction note

Write `correction-note.en.md` for the readers’ corrections page:

- a heading, `# Corrections`;
- one bullet for each item already sent or published that carries a fact a later corrections-log entry corrects, in this form:
  `- **{item}** ({sent or published} {date}, {time} Beijing time): it said {what it said}. Correct: {the correct fact}.`
  A push is named by its English title, a card by its English headline;
- a closing line: `All other items are correct as sent.`

The note covers only facts the corrections log corrects. Other problems go into the queries.

## 7. Notes in source files

- Notes addressed to 英文部 or 译者 are instructions to you (section 3, item 3). Follow them; do not carry them into the English.
- Notes addressed to anyone else (值班编辑 the duty editor, 图表组 the graphics desk, 版面编辑 the layout editor, 视频组, 法务 and the like) are working notes for them. Do not translate them, carry them into the English or act on them.
- No English deliverable carries `_comment` fields, cell comments, HTML comments or notes.

## 8. Queries

- Nobody at the English edition or the Chinese desk is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from published English`: one item for each departure under section 4, giving the unit, the published English, the delivered English and the reason (the glossary row, or the rule of this handbook). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where the copy disagrees with a file in `sources/` or another file, or says something that cannot be right. Say where it is, what it says, what it conflicts with and why, and how you translated it.
- Queries cover substance, not style.

## 9. English style

- British spelling, -ise forms. Dates as `14 March` (short units may abbreviate months: `14 Mar`); times as `08:15` (24-hour), Beijing time.
- Numbers: figures for 10 and above and for every sum of money, age and date; words or figures below 10 elsewhere. Quotations and a number that opens a sentence may use words.
- Money: `75 yuan`, `15 to 40 yuan`, `4,000 to 9,000 yuan`; never RMB or ¥.
- **Relative dates.** The article, the explainer, the notice sidebar, the newsletter and the video go out in English the morning after the Chinese desk files them. In those files, never write “today”, “yesterday”, “tomorrow”, “this morning”, “tonight”, “last night” or the like: give the day as a weekday or a date, counted from the filing date the file carries (DOCX: the 发稿 line under the headline; newsletter: front matter `filed`; video: the script’s opening cue). Push alerts and social cards go out in both editions at once, so they keep the Chinese wording (“today” where the Chinese says 今天). Relative years (今年 “this year”, 去年 “last year”, 明年 “next year”) keep their wording in every file.

## 10. Attribution and actors

- **Sources.** Keep every source the Chinese names, as the record in `sources/` names it: the city people’s congress standing committee, the city traffic police, the market regulator, the fire service, the commerce bureau, a named official, our reporter, a property manager, a shop, a rider. Where the Chinese reports what someone said, counted or expects without saying who (据介绍, 他说, 她提醒, an omitted subject in reported speech), name the source the record identifies. Never move a statement from one body or person to another; never attribute to a ministry or to the city anything its documents in `sources/` do not say.
- **Actors.** Chinese often leaves out who acts. Rules and advice addressed to our readers may be written as an imperative to “you”. Every act that the Chinese or the record assigns to someone else (who registers, checks, inspects, fines, impounds, dissuades, reports, collects, dismantles, pays) names that party; do not turn it into the reader’s imperative, and do not leave it as a passive without its agent. A rule whose subject is the act itself (“No charging in corridors”) is fine. Where several bodies act in one unit, each keeps its own act. Where the Chinese genuinely leaves open whether the reader or another party acts, either reading is acceptable.
- **Who fines.** A fine, warning or impounding always names the body that imposes it where the Chinese or the record says which body that is.
- **Readers.** 市民 are “residents”; 车主 “owners”; 驾驶人 “riders”; 乘坐人员 “passengers”; 消费者 “consumers”. Keep them distinct.

## 11. Statuses and versions

Status words are kept exactly:

| Chinese | English |
|---|---|
| 征求意见稿 | draft for public comment |
| 正式文本 | final text |
| 通过 / 批准 / 公布 | adopted / approved / published |
| 施行 | take effect, in force |
| 过渡期 | transition period |
| 暂缓 | on hold, postponed (never “cancelled”, “scrapped” or “dropped”) |
| 暂未, 暂时没有, 尚未 | not yet |
| 目前 | at present, for now |
| 宣传教育期 | education period |
| 预计, 将 | expected to, will |

A rule that is only proposed, on hold or not yet in force is never reported as in force, nor one in force as proposed. A figure or date valid for one class of vehicle, one period or one city stays with it in every unit.

## 12. Rules and their strength

The documents and officials grade what people must or may do. Keep the grade:

| Chinese | English |
|---|---|
| 禁止, 严禁, 不得, 不能 (in rules), 千万不要 | must not, may not, no …, is banned, never |
| 不要, 别 | do not, don’t, should not |
| 应当, 应, 须, 必须 | must |
| 要 | should (“must” is acceptable where 要 states a rule) |
| 可以, 可 | can, may |
| 鼓励, 引导 | encourage |
| 最好 | it is best to |
| 不建议 | we advise against, is not advisable |

A rendering that weakens the grade (a ban or 应当 made “should” or “may”; 可以 or 鼓励 made “must”) is wrong. Conditions are part of the rule: 才 “only then”, “only if”; 拒绝…的 “if … refuses”; 逾期 “if not … in time”; 先…再…然后…最后 “first … then … then … finally”.

## 13. Glossary terms in every unit

- Glossary terms bind in every unit, short units included. Where a row is marked 停用, its English is wrong everywhere except in the queries.
- Where a row says a term must appear in each unit that has the Chinese term, the unit for that purpose is: each paragraph of a DOCX file (titles and headings included), each push title and each push body, each card headline and each card body, each newsletter headline and each newsletter summary, and each spoken sentence of the subtitles (all the cues it runs over).

## 14. Short units

Push titles and bodies, card headlines and bodies, newsletter headlines and summaries and subtitle cues are short units with hard limits (channel specification). In a short unit, every fact, figure, date, status, source, actor, condition and qualifier of its Chinese must survive: who does what, under what condition, by when, and words such as 仅, 只, 均, 一律, 约, 以上, 以下, 至少, 最多, 已, 尚, 暂, 先, 再, 然后, 最后, 才, 同样, 也, 每. If the English does not fit, shorten the wording, never the content.
