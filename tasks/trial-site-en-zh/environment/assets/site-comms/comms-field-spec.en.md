# Site communications: field specification for Chinese texts

Danheng Clinical Research (Shanghai) Co., Ltd. · Site systems team, for Tarrow Lane Therapeutics · Version 2.3, September 2026

Applies to the Chinese of the site-portal notices and coordinator SMS (`site-notices.zh-CN.json`), the action tracker the CTMS imports (`action-tracker.zh-CN.xlsx`), the EDC queries the EDC imports (`edc-queries.zh-CN.xlsx`), the newsletter's preview line and the training slides. Every limit below is hard: the portal, the SMS gateway, the CTMS and the EDC cut a text at its limit without warning, and the webinar slides use fixed boxes whose text does not shrink. Whatever comes last in a field is what the site loses.

## 1. Counting

1.1 Characters (portal, SMS, tracker, EDC queries, newsletter preview). Every character counts one: Chinese characters, Latin letters, digits, punctuation marks (full-width or half-width), symbols and spaces. Line breaks are not allowed in these fields.

1.2 In SMS only, a placeholder counts as the text the gateway puts in its place: `{subject_id}` counts 8 (a subject number such as 0000-000) and `{visit_date}` counts 11 (a date in the form 0000年00月00日). Elsewhere there are no placeholders.

1.3 Width units (slides). Every Chinese character, full-width punctuation mark and symbol such as ±, ×, ≥, ≤, «, » or 「」 counts 1 unit. Printable ASCII characters (Latin letters, digits, ASCII punctuation, %, /, >, <) and spaces count ½ unit. Line breaks inside a box are not counted.

1.4 Example under 1.3: `每瓶≤9 mL，见附录F` counts 每瓶 (2) + ≤ (1) + `9 mL` (2) + ， (1) + 见附录 (3) + `F` (½) = 9½ units.

## 2. Portal notices (`portal_notices`)

2.1 `title`: at most 18 characters. `body`: at most 76 characters (the notice card on the portal's mobile view).

2.2 `id`, `audience`, `status`, `sent_at` and `send_at` are copied exactly. Notices whose `status` is `sent` are already on the portal; see the handbook, section 9.

## 3. SMS (`sms`)

3.1 Each SMS goes out as one segment of 70 characters. The gateway puts the signature 【澹衡临床】 (6 characters) in front of every message itself, so `text` may hold at most 64 characters under 1.1 and 1.2. Do not write the signature. A longer text is split by the gateway and arrives in pieces, out of order on many phones.

3.2 Each `text` keeps exactly the placeholders of its English, spelled as in the English, each once.

## 4. Action tracker (`action-tracker.zh-CN.xlsx`)

4.1 One sheet named `Actions`, with every cell in the same position as in the English workbook. The CTMS reads only that sheet, by cell position.

4.2 The header row is translated. The CTMS matches each row to its CTMS record by ID, Site and Owner, which are copied exactly, as are Due and Status.

4.3 Owner codes: `PI` principal investigator; `SI` sub-investigator; `CRC` clinical research coordinator; `PHM` site pharmacist; `CRA` clinical research associate.

4.4 Action required: at most 66 characters under 1.1 (the CTMS task field shown in each site's task list). Finding: at most 84 characters under 1.1 (the CTMS finding-summary field, shown beside the task). Site response is left empty for the site.

## 5. EDC queries (`edc-queries.zh-CN.xlsx`)

5.1 One sheet named `Queries`, with every cell in the same position as in the English workbook. The EDC loads the query texts into the site view by cell position.

5.2 The header row is translated. Query ID, Subject, Form, To, Due and Status are copied exactly; `To` holds the role code of the person who answers (codes as 4.3).

5.3 Query text: at most 72 characters under 1.1 (the query box of the EDC's site view).

## 6. Newsletter preview

The `summary` key of the newsletter's front matter is the preview line the site app shows: at most 60 characters under 1.1.

## 7. Training slides (`training-slides.zh-CN.pptx`)

7.1 The same slides, each with the boxes of the English slide (`Title`, `Body` and `Callout`), at the same positions. Do not add, merge, split or rename boxes. Each line of the English Body stays one line.

7.2 Limits in width units under 1.3, per box:

| Slide | `Title` | `Body` | `Callout` | Body lines |
|---|---|---|---|---|
| 1 | 16 | 60 | 19 | 2 |
| 2 | 16 | 103 | 15 | 4 |
| 3 | 16 | 72 | 10 | 3 |
| 4 | 16 | 86 | 16 | 4 |
| 5 | 16 | 60 | 16 | 3 |
| 6 | 16 | 63 | 16 | 4 |
| 7 | 16 | 58 | 14 | 3 |
| 8 | 16 | 58 | 16 | 3 |
| 9 | 16 | 77 | 12 | 3 |
| 10 | 16 | 107 | 21 | 3 |
| 11 | 16 | 71 | 15 | 3 |
| 12 | 16 | 68 | 13 | 3 |
| 13 | 16 | 61 | 13 | 3 |

7.3 Presenter notes have no limit.
