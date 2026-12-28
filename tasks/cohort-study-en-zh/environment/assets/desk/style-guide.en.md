# Chinese edition style guide: Health & Science

The Brackwater Times, Chinese edition (布拉克沃特时报中文版). Edition 2026.3, Sept. 14, 2026. Maintained by Wen Ruolan, editor, Chinese edition Health & Science. This guide applies to staff and contract translators. Where a later written instruction from the Chinese desk differs, the later instruction prevails.

## 1. Readers

Our readers are Chinese-speaking adults in the United States and Canada, many of them 50 or older, many of them caring for parents. Most read Simplified Chinese on their phones. They make health decisions on what we publish: what to drink, what to ask a doctor, whether to worry. Write for an intelligent reader without a science background.

## 2. Translation packages

The English newsroom sends a package: the story and any companion pieces, alerts, social cards and video subtitles. Unless the request says otherwise:

- Everything in the English package is translated in full, into one Chinese file per English file, keeping the English file's structure (headings, paragraphs, keys, rows, cues).
- Source material in the package (news releases, study papers, interview transcripts) is reference. Where an English item quotes it, translate the quotation from the English item.
- Deliverables keep the English file's base name with `.zh-CN` before the extension, except the queries file (section 11).

## 3. Language and register

Simplified Chinese with mainland usage and full-width Chinese punctuation. Plain, calm and precise: no exclamation marks, no alarm words (惊人, 可怕, 重磅) that the English does not carry. Headlines and alerts are complete statements, not teasers.

## 4. Names

- People: give the Chinese transliteration following Xinhua usage, with the English name in parentheses at its first mention in each long-form item (story, explainer, Q&A). Afterwards use the Chinese surname. Keep 博士 or 医生 as the English uses Dr.; describe the person's role as the English does.
- Institutions, studies and journals: use the established Chinese name where one exists (美国国立卫生研究院, 世界卫生组织, 美国食品药品监督管理局). Otherwise translate the name and give the English in parentheses at first mention in each long-form item. Journal titles take 《》.
- Short formats (alerts, cards, subtitles) use the Chinese name alone, or a widely known abbreviation such as NIH.
- Our own name: 布拉克沃特时报.

## 5. Terminology

- Medical, epidemiological and statistical terms follow the standard Chinese terms published by the China National Committee for Terms in Sciences and Technologies (全国科学技术名词审定委员会; terms searchable at termonline.cn). In long-form items, explain a technical term in plain words at its first appearance.
- Use one Chinese name for each study term (the exposure, the comparison group, the outcome, the study's name) throughout a package, in every file and channel. A short form is introduced in the story. Once a Chinese item in the package has been published (section 9), later items keep the terms it used.

## 6. Reporting research

These are house standards, and they apply to every format, however short.

1. **Association is not causation.** Where the English says a finding was linked to, tied to or associated with something, or that a group had a higher risk, the Chinese reports an association. Do not write that the exposure causes, raises, increases or leads to the outcome unless the English itself says so.
2. **Keep the scope of a finding.** Who was studied, how much of the exposure, over what period and compared with whom stay with the finding wherever the English gives them, and so does any hedge or qualifier the English attaches to it. A shorter format is not a reason to state a finding more firmly than the English does.
3. **Relative and absolute risk.** A percentage difference in risk is relative. Never present it as a share of people or as a chance of getting the disease. Keep "per 1,000 people" figures as the English gives them.
4. **Attribution.** Every finding is attributed as the English attributes it: to the researchers, the study, the journal or the funder. A funder is not the author of a study. An outside expert's view is never attributed to the study team, and the study team's view is never attributed to an outside expert. Keep the English distinction between what someone said in an interview, in a statement or in a paper.
5. **Quotes.** Translate quotations faithfully, in the speaker's register. Do not tidy a spoken quote into a claim the speaker did not make.

## 7. Numbers and units

- Arabic numerals for figures, percentages, ages, years and times; 万 is allowed for figures of 10,000 or more in long-form items. Use % in all formats.
- Keep US customary units as the English gives them; add the metric equivalent in parentheses at the first mention in each long-form item (12 fl oz = 约355毫升).
- Times are Eastern Time (美东时间) as the English gives them. Dates: 11月3日; add 周二 etc. where the English names the day.

## 8. Channel specifications

### 8.1 Push alerts

The iOS display limits of our Chinese app's push provider: a title shows at most 20 Chinese characters or 40 Latin characters, and the lock screen and notification centre show at most 110 characters, 55 Chinese characters, of the body; anything longer is cut off with an ellipsis. So:

- Title: at most 40 units. Body: at most 110 units.
- Units: a Chinese character, a full-width punctuation mark or any other non-ASCII character counts 2; an ASCII letter, digit, half-width punctuation mark or space counts 1.
- The Chinese file mirrors the English file: same keys, same alert ids, same `status`, `time`, `audience` and `link` values; only `title` and `body` are translated. For an alert already sent in Chinese, `title` and `body` are exactly as sent (section 9).

### 8.2 Social cards

The card template is 1080 × 1350 px. Text boxes, at the template's fixed font sizes:

| Field | Box | Limit |
|---|---|---|
| Headline | one line, 72 px | 13 units |
| Card text | four lines, 56 px | 64 units |
| Source line | one line, 34 px | 28 units |

Units: a Chinese character or full-width punctuation mark counts 1; an ASCII letter, digit, half-width punctuation mark or space counts 0.5. The template does not shrink text, so text over the limit does not fit the box.

The post copy goes out on X and must stay within X's limit of 280 weighted characters as X counts them: each character in the Latin, general punctuation and similar ranges counts 1 (code points U+0000–U+10FF, U+2000–U+200D, U+2010–U+201F and U+2032–U+2037); every other character, including Chinese characters and full-width punctuation, counts 2; each link counts 23 whatever its length. Keep the link at the end of the post, unchanged.

The Chinese workbook keeps the English workbook's sheet, columns, card ids and post times; translate the headline, card text, source line and post copy.

### 8.3 Subtitles

Our subtitle specification follows the major streaming services' Simplified Chinese guides:

- At most 16 characters per line and at most two lines per subtitle. Every character counts 1: Chinese characters, letters, digits, spaces and punctuation.
- Reading speed: at most 9 characters per second, counting the characters of both lines over the subtitle's duration.
- Keep the English file's subtitle numbers and timings exactly. A sentence may be split differently across consecutive subtitles where Chinese word order needs it.
- No commas or full stops: use a single half-width space where a pause is needed. Question marks, quotation marks, colons, the enumeration comma (、) and the ellipsis (…) may be used.
- On-screen text, marked [ON SCREEN: …] in the English file, is translated inside full-width parentheses （…） without the label.
- Subtitle what the speaker means, not every false start: fillers, repetitions and abandoned starts may be dropped, but every hedge, qualifier and figure the speaker states stays.
- Arabic numerals for figures and percentages; one to ten may be written in characters.

### 8.4 Long-form files

Story and explainer: Word files with the English file's title, subtitle, byline line and subheads, in the same order. The reader Q&A: Markdown with the English file's headings and question order.

## 9. Corrections and published items

- The English newsroom's corrections log prevails over any copy it corrects. Apply a logged correction to every Chinese item not yet published, including items whose English file has not yet been updated.
- The Chinese desk's sent log (desk/sent-log.zh-CN.json) records what we have already published in Chinese. Published items are not edited in our files: keep them exactly as published.
- When a logged correction affects an item we have already published in Chinese, write a Chinese correction note (correction-note.zh-CN.md). The note opens with the heading 更正, then one paragraph for each affected published item: the channel, the time it went out (ET), what it said, and the corrected fact, following the English correction's wording for the fact. It lists only items that carried the error. It is appended to the Chinese story when the story is published, so the story itself does not carry a separate correction line.

## 10. Notes addressed to others

English files sometimes carry notes from editors to other desks (graphics, photo, social, video). They are not for readers: do not translate them and do not carry them into the Chinese file.

## 11. Queries

Translators do not change facts, figures or quotations: translate as filed and raise a query. Queries go in `translator-queries.en.md`, in English, as a Markdown table with the columns: #, File and location, English as filed, Issue, Chinese as delivered. Include anything you were unsure of that the desk should check before publication.
