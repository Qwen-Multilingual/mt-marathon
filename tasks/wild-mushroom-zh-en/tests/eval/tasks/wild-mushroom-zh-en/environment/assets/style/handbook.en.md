# Diancui News English: translation handbook

**From:** Philippa Thorncastle, Chief Editor, Diancui News English
**Edition:** 1 June 2026
**Applies to:** every job in which we translate the Chinese desk's copy for the English app, site, newsletter and social channels. The glossary (`style/glossary.csv`) and the channel specification (`style/channel-spec.en.md`) apply alongside it.

## 1. Folders and what is translated

- `desk/` holds the Chinese desk's copy for the package: the article, the reader explainer and the notice sidebar (DOCX), the push alerts and the live page's key points (JSON), the social cards and the species card (XLSX), the newsletter items (Markdown) and the video script (SRT). Translate all of it.
- `sources/` holds what the bodies we report on issued (notices, bulletins, hospital updates) and our reporter's briefing notes. They are the record of what each body and each person said, found, counted and advised. They are read, not translated. Where the desk's copy quotes a passage from one of them, the passage is translated where it is quoted, as part of that copy.
- `published/` holds our earlier story in Chinese, the English we published from it, and the Chinese desk's revision note on what today's article carries over. Read, not translated.
- `style/` holds our rules and records: this handbook, the glossary, the channel specification, the email thread for the job and the Chinese desk's corrections log.

## 2. Deliverables

- One English file for each file in `desk/`, named after it with `.en` in place of `.zh-CN` (`article.zh-CN.docx` becomes `article.en.docx`), plus `correction-note.en.md` (section 6) and `translator-queries.en.md` (section 8). Put every deliverable directly in the output folder, without subfolders.
- Each deliverable keeps its source's structure:
  - DOCX: one English paragraph for each Chinese paragraph, in the same order and with the same styles.
  - JSON: the same keys, items and order. Translate `title` and `body` (in the live page, its `title` and each key point's `text`); copy every other field unchanged, except `lang`, which you set to `en`.
  - XLSX: the same sheets, rows, columns and cells; translate the text cells; keep IDs, times, limits and numbers as they are. In the species card, fill the English-name column (section 13) and treat the other columns as the channel specification sets out.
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
- Where a unit's Chinese is the same as in the earlier story in `published/`, reuse its published English verbatim. Do not retranslate, restyle or improve it.
- There are two exceptions: the published English uses a term the glossary now marks 停用, or it says something different from its Chinese as this handbook reads it. Then change only what is needed and list the departure in the queries. Where the published English leaves without its actor an act that the record in `sources/` assigns to someone, you may name that actor (section 10); that too is a departure and is listed. A change the corrections log requires is not a departure.
- A changed unit is translated from its current Chinese, and a new unit is translated. The revision note in `published/` says what the desk carried over; compare the Chinese yourself.

## 5. Corrections and the timing rule

- The Chinese desk records corrections in `style/corrections-log.zh-CN.md`. Each entry applies to all desk copy, in Chinese and English, from its time, whatever the file. Files in `sources/` are never corrected by it.
- Push alerts, social cards and the live page's key points go out in both editions at once: when the Chinese desk sends a push, publishes a card or posts a key point, our app sends or publishes it in English too, from your file. An item counts as sent or published from the time its `status` and `sent_at` or `published_at` say it went out.
- Pushes, cards and key points that went out before this job's file arrived were sent in English from the file the translator delivered earlier in the day; your file replaces that file in the app's archive, which readers see. So an item sent or published before an entry keeps its text: translate it as it stood when it went out, with the facts it carried then. Everything else (the article, the explainer, the newsletter, the species card, the video and every push, card or key point not yet out) goes out with this job and is corrected.

## 6. Correction note

Write `correction-note.en.md` for the readers' corrections page:

- a heading, `# Corrections`;
- one bullet for each item already sent or published that carries a fact a later corrections-log entry corrects, in this form:
  `- **{item}** ({sent or published} {date}, {time} Beijing time): it said {what it said}. Correct: {the correct fact}.`
  A push is named by its English title, a card by its English headline, a key point by `Live page` and its time (hh:mm);
- a closing line: `All other items are correct as sent.`

The note covers only facts the corrections log corrects. Other problems go into the queries.

## 7. Notes in source files

- Notes addressed to 英文部 or 译者 are instructions to you (section 3, item 3). Follow them; do not carry them into the English.
- Notes addressed to anyone else (值班编辑 the duty editor, 图片组 the picture desk, 版面编辑 the layout editor, 美编 the designer, 视频组 and the like) are working notes for them. Do not translate them, carry them into the English or act on them.
- No English deliverable carries `_comment` fields, cell comments or notes.

## 8. Queries

- Nobody at the English edition or the Chinese desk is available before we publish. Translate everything; never leave a unit untranslated or hold a file back.
- Write `translator-queries.en.md` in English, with two sections:
  - `## Departures from published English`: one item for each departure under section 4, giving the unit, the published English, the delivered English and the reason (the glossary row, or the rule of this handbook). One item may cover several units that depart for the same reason.
  - `## Source queries`: one item for each point where the copy disagrees with a file in `sources/` or another file, or says something that cannot be right. Say where it is, what it says, what it conflicts with and why, and how you translated it.
- Queries cover substance, not style.

## 9. English style

- British spelling, -ise forms. Dates as `14 July`; times as `10:20` (24-hour), Beijing time.
- Numbers: figures for 10 and above and for every count of people, incidents and hours; words or figures below 10 elsewhere. Quotations and a number that opens a sentence may use words.
- **Relative dates.** The article, the explainer, the notice sidebar, the newsletter, the species card and the video go out in English the morning after the Chinese desk files them. In those files, never write "today", "yesterday", "tomorrow", "this morning", "tonight", "last night" or the like: give the day as a weekday or a date, counted from the filing date the file carries (DOCX: the 发稿 line under the headline; newsletter: front matter `filed`; video: the script's opening cue; species card: the 制表 line). Push alerts, social cards and the live page go out in both editions at once, so they keep the Chinese wording ("today" where the Chinese says 今天).

## 10. Attribution and actors

- **Sources.** Keep every source the Chinese names, as the record in `sources/` names it: the county health bureau, the county CDC, the county people's hospital, a named official or doctor, our reporter, a family member, a tour guide. Where the Chinese reports what someone said, found, counted or expects without saying who (据介绍, 该负责人表示, 他说, 她提醒, an omitted subject in reported speech), name the source the record identifies. Never move a statement from one body or person to another; never attribute to the provincial health commission anything its notices in `sources/` do not say.
- **Actors.** Chinese often leaves out who acts. Advice addressed to our readers may be written as an imperative to "you". Every act that the Chinese or the record assigns to someone else (a public body, a hospital or doctor, a business and its staff, a family member, anyone else) names that party; do not turn it into the reader's imperative, and do not leave it as a passive without its agent. A ban or advice whose subject is the act itself ("No picking of unfamiliar wild mushrooms") is fine. Where the Chinese genuinely leaves open whether the reader or another party acts, either reading is acceptable.
- **Readers.** 群众 and 广大人民群众 are "the public"; 市民 "residents"; 游客 "visitors" or "tourists"; 村民 "villagers". Keep them distinct.

## 11. Case status and counts

- Status words are kept exactly: 疑似 "suspected"; 确诊 "confirmed"; 初步判断 "initially identified as", "a preliminary assessment"; 不排除 "cannot rule out", "has not ruled out"; 尚未 "has not yet", "not yet"; 暂 "for now", "temporarily". A suspected or preliminary case is never reported as confirmed, nor a confirmed one as suspected.
- Count categories are kept apart: 中毒 "fell ill", "poisoned" (people) or "poisoning incidents" (起); 就诊 "sought treatment", "were seen at hospital"; 住院 "admitted", "in hospital"; 危重 "in critical condition" ("critical" in short units); 死亡 "died". 起 counts incidents and 人 counts people; never merge them or put one figure in the other's place.
- A figure valid for one incident, one county or one season stays with it in every unit.

## 12. Advice and its strength

The Chinese desk and the notices grade their advice. "Advice" here means every recommendation or instruction in the copy, including what officials say the public, businesses or other bodies should or must do. Keep the grade:

| Chinese | English |
|---|---|
| 严禁, 禁止, 不得, 不能, 切勿, 千万不要 | must not, never, do not |
| 不要, 别 | do not, don't, never, should not |
| 应, 应当, 要 (in advice; 都要, 同样要 and 也要 are 要) | should |
| 一定要, 务必, 必须, 须 | must, be sure to |
| 尽量 | try to, as far as possible |
| 不宜 | it is best not to, is not advisable |
| 宜, 最好 | it is best to, preferably |
| 可, 可以 | can, may |

The table is our house style. A rendering that weakens the grade (a 须 or a ban made "should" or "may"; 尽量 or 最好 dropped) or turns 尽量, 最好, 可 or 可以 into a command is wrong; "must" for 应 or 要 is acceptable but not house style.

A condition on advice is part of it: 一旦 "as soon as", "once"; 即使 "even if"; 立即, 第一时间 "immediately", "straight away", "at once"; 携带 "bring"; 先 … 再 "first … then".

## 13. Species names

- The glossary gives each species' English name and its scientific name (binomial). Use the English name the glossary marks 在用.
- **First mention.** In each unit, the first mention of a species in running text gives its English name followed by the binomial in brackets, for example "chicken of the woods (Laetiporus sulphureus)"; italics are optional. Later mentions in the same unit give the English name only. Titles, headlines and section headings are not running text: a species named there is not its first mention, and they take no binomial.
- **Units for this rule.** The article is one unit, the explainer one, the notice sidebar one, each newsletter item one, each push alert one, each social card one, the live page one (all its key points together), the video's subtitles one (the whole file), and each row of the species card one, whose Latin-name column counts as the first mention.
- A genus or group (鹅膏 amanitas, 牛肝菌 boletes, 野生菌 or 菌子 wild mushrooms) takes no binomial.

## 14. Short units

Push titles and bodies, card headlines and bodies, the live page's key points, newsletter headlines and summaries, species-card cells and subtitle cues are short units with hard limits (channel specification). In a short unit, every fact, figure, status, source, actor, condition and qualifier of its Chinese must survive: who says or does what, under what condition, for how long, and words such as 仅, 只, 均, 一律, 约, 以上, 至少, 最多, 已, 尚, 暂, 先, 再, 随后, 陆续, 立即, 一旦, 即使, 每, 也. If the English does not fit, shorten the wording, never the content.
