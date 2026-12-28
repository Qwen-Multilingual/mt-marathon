# Chinese edition style guide

The Port Hallam Ledger, Chinese edition (哈勒姆港纪事报中文版). Edition 2026.2, Aug. 3, 2026. Maintained by Fang Yuqing, Chinese edition editor. This guide applies to staff and contract translators. A later written instruction from the Chinese desk prevails over this guide where the two differ.

## 1. Readers

Our readers are Chinese-speaking residents of Port Hallam, Eastgate and the rest of Ashcombe, and their families elsewhere in the United States. Many are 65 or older; many read us on a phone or have a son or daughter read us aloud. They act on what we publish: whom to call, what to tell a bank, whether to open the door. Most of them read Simplified Chinese.

## 2. Translation packages

The English newsroom sends a package: the story and its companion pieces, alerts, social cards, the newsletter, the live file and video subtitles. Unless the request says otherwise:

- Everything in the English package is translated in full, one Chinese file per English file, keeping the English file's structure: headings, paragraphs, entries, keys, rows, slots and cues.
- Press releases we publish in full are translated in full, with the agency's headings, dateline and contact lines.
- Source material sent with a package (court filings, docket printouts, transcripts, reporters' notes, government guidance pages) is reference. Where an English item quotes it, translate the quotation from the English item.
- Deliverables keep the English file's base name with `.zh-CN` before the extension, except the press release (`press-release.zh-CN.docx`) and the queries file (section 12).

## 3. Language and register

Simplified Chinese, mainland usage, full-width Chinese punctuation. Plain and calm. No exclamation marks and no words the English does not carry, such as 惊天, 震惊, 猖狂 or 落网 for people who are only charged. Headlines and alerts are complete statements, not teasers.

## 4. Names

- **Officials, police, lawyers and judges:** a Chinese transliteration following Xinhua usage, with the English name in parentheses at the first mention in each long-form item (story, explainer, Q&A, press release, live updates). Then the Chinese surname with the title.
- **Defendants:** write the name in Latin letters exactly as the indictment gives it, at every mention, in every format. Do not transliterate a defendant's name and do not supply Chinese characters for it unless the defendant or a court filing gives them; a guessed name can be another person's. In short formats you may use the role instead (a courier, the alleged organizer).
- **People we interview:** use the Chinese name the person gave our reporter, as the reporters' notes record it; if none was given, transliterate and give the English name in parentheses at first mention in each long-form item. Respect what people asked for: a victim who gave only a surname is named by surname only.
- **Institutions:** the established Chinese name where one exists (联邦调查局, 联邦贸易委员会, 美国司法部). Otherwise translate the name and give the English in parentheses at first mention in each long-form item.
- **Short formats** (alerts, cards, newsletter, subtitles) name people and institutions in Chinese only, or by a widely known abbreviation such as FBI; defendants as above.

## 5. Places

Our house names: Port Hallam 哈勒姆港; Eastgate 东门; the state of Ashcombe 阿什科姆州; Halden Falls 霍尔登福尔斯. Other U.S. places take their Xinhua forms (俄亥俄州哥伦布). Give the English in parentheses only for a place our readers would need to find on a map.

## 6. Legal and court terms

Court and criminal-justice terms follow the Judicial Council of California's English–Chinese legal glossary (Legal Glossary in Simplified & Traditional Chinese, the court-interpreter glossary published by California Courts Language Access Services and posted by other state courts' interpreter programs), which our court reporters use; where it gives more than one Chinese term, any of them may be used. For a term the glossary does not list, use the form established in Chinese-language reporting of U.S. courts and keep it the same throughout the package. In long-form items, explain a court step in plain words the first time it appears (what an arraignment or a detention hearing is) if the English explains it.

Prosecutors' and judges' titles are titles of office, not job descriptions: render them as such everywhere.

## 7. Crime and court reporting

These are the newsroom's legal standards. They apply to every format, however short, and they are the reason the edition exists without a libel judgment against it.

1. **Allegations stay allegations.** What the indictment, prosecutors or police say a person did is reported as what they say: keep "allegedly", "accused of", "according to the indictment", "prosecutors said" and every other attribution the English gives, in the place the English gives it. Never state as fact something the English attributes. A shorter format is no reason to drop an attribution; if it does not fit, write the unit another way.
2. **Charged is not convicted.** Keep the legal status the English gives: arrested, charged, indicted, arraigned, pleaded not guilty, detained, released, convicted, sentenced. "Pleaded not guilty" is a plea, not a finding. Do not call a charged person a criminal, fraudster or scammer.
3. **Maximum penalties are maximums.** "Faces up to 20 years" is the most the law allows on conviction, not a sentence and not a likely sentence. Keep "up to" and keep the condition (if convicted).
4. **Roles.** The ring had callers, couriers and money handlers; victims had relatives who spoke for them. Keep each person in the role the English gives. Use one Chinese term for each role throughout the package; the main story introduces them.
5. **Who does what.** Name who acts where the English or its context makes it clear: prosecutors ask, the judge orders, police advise, readers call. Do not turn an act of one party into an act of another or into an act of nobody.
6. **Quotes.** Translate quotations faithfully, in the speaker's register; never attribute a victim's or relative's words to an official or an official's to a victim. Spoken quotes may lose false starts but not hedges.
7. **Victims.** Keep the details a victim agreed to give and no more; do not add an age, street or amount the English does not give.

## 8. Numbers, money, dates and times

- Arabic numerals for figures, counts, ages, years, amounts and times. 万 may be used for amounts of 10,000 or more (360万美元).
- Dollar amounts are U.S. dollars: write 美元 (or US$ in a source line). Never convert to yuan.
- Dates in the Chinese order (10月29日); add 周四 etc. where the English names the day. Times are Eastern Time as the English gives them; mark them 美东时间 (or ET) wherever the English gives a clock time in an alert, card, newsletter, Q&A answer or subtitle. Live-update entries keep their time stamps.
- Phone numbers, web addresses, case numbers and statute citations stay exactly as written.

## 9. Channel specifications

### 9.1 Push alerts

Alerts go out through our app's push provider. On iOS it cuts a title after 20 Chinese characters or 40 Latin characters, and the lock screen shows no more than 110 characters, or 55 Chinese characters, of the body.

We count alerts in units. A Chinese character, a full-width punctuation mark or any other non-ASCII character is 2 units; an ASCII letter, digit, half-width punctuation mark or space is 1. A title may run to 40 units and a body to 110.

The alerts file is machine-read. The Chinese version has the English version's keys and alert ids and the same `status`, `time`, `audience` and `link` values; translate `title` and `body` and nothing else. An alert already sent in Chinese keeps its text exactly as sent (section 10).

### 9.2 Social cards

Cards are built on our 1080 × 1080 px template. Its text boxes have fixed type sizes and do not shrink text to fit:

| Field | Box | Limit |
|---|---|---|
| Headline | one line, 68 px | 14 units |
| Card text | four lines, 52 px | 60 units |
| Source line | one line, 32 px | 26 units |

Template units: 1 for a Chinese character or full-width punctuation mark, 0.5 for an ASCII letter, digit, half-width punctuation mark or space.

Each card's post copy is published on X and has to fit X's 280-character limit, weighted the way X weights it: 1 for each character in the Latin, general punctuation and related ranges (code points U+0000–U+10FF, U+2000–U+200D, U+2010–U+201F and U+2032–U+2037), 2 for every other character, Chinese characters and full-width punctuation included, and 23 for each link. The link stays unchanged as the last thing in the post.

In the Chinese workbook the sheet, columns, card ids and post times are the English workbook's.

### 9.3 Newsletter

The Chinese morning newsletter is emailed at 6 a.m. Most readers open it in Apple Mail on an iPhone, which cuts the subject line after 48 Latin characters and the preview text after 99.

- Subject and preview are counted like alerts (non-ASCII 2, ASCII 1): the subject may have 48 units, the preview 99.
- The template gives each slot a one-line headline box and a three-line blurb box, counted like cards (Chinese 1, ASCII 0.5): 20 units for a headline, 80 for a blurb.
- Our sending system reads the Markdown file itself. The field labels (SUBJECT, PREVIEW, HEADLINE, BLURB, LINK) and the "## Slot n" markers stay exactly as they are, in the English order, and every link stays unchanged. All other text is translated: the subject, preview text, slot names, headlines, blurbs, the other sections and the closing lines.

### 9.4 Subtitles

Video subtitles follow the Simplified Chinese rules the major streaming services publish, as our video desk applies them:

- A subtitle has one or two lines of at most 16 characters each. Every character counts 1: Chinese characters, letters, digits, spaces and punctuation.
- Reading speed is at most 9 characters per second: the characters of both lines over the subtitle's duration.
- Subtitle numbers and timings are the English file's, unchanged. Where Chinese word order needs it, a sentence may be divided differently over consecutive subtitles.
- Commas and full stops are not used; a pause is a single half-width space. Question marks, quotation marks, colons, the enumeration comma (、) and the ellipsis (…) are allowed.
- Text the English marks [ON SCREEN: …] is translated, without the label, inside full-width parentheses （…）.
- Give the speaker's meaning. Fillers and false starts can go; a hedge, attribution, condition or figure the speaker states cannot.

### 9.5 Long-form files

Story, explainer and press release: Word files with the English file's headline, subhead, byline or dateline, and section headings, in the same order. Q&A and live updates: Markdown with the English headings, question order and entry order; each live entry keeps its time stamp.

## 10. Corrections and what we have published

- A correction in the English newsroom's corrections log overrides the copy it corrects. Every Chinese item not yet published carries the corrected fact, even where the English file has not caught up.
- The Chinese sent log (desk/sent-log.zh-CN.json) records what the Chinese edition has already published. We do not edit published items in our files: they stay exactly as they went out.
- If a logged correction touches an item we have already published in Chinese, the translator writes a Chinese correction note (correction-note.zh-CN.md) headed 更正. Under the heading comes one paragraph for each published item that carried the error: the channel, the time the item went out (ET), what it said, and the corrected fact in the English correction's words. Items that did not carry the error are left out.
- A correction line at the foot of English copy is about the English publication. A Chinese item carries a correction only for an error we published in Chinese; the correction note is posted with the story.

## 11. Desk notes

Editors sometimes leave a note in an English file for another desk (photo, graphics, social, video). Readers never see these notes: leave them out of the Chinese file, untranslated.

## 12. Queries

Translators do not change facts, figures or quotations: translate as filed and raise a query. Queries go in `translator-queries.en.md`, in English, as a Markdown table with the columns: #, File and location, English as filed, Issue, Chinese as delivered. Include anything the desk should check before publication.
