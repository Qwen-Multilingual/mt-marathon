# Notice format specification: postcard, email, text messages, call-centre script

Ridgeby Claims Administration · Notice production · Version 4, October 2026
Applies to the Chinese versions of `notices/postcard-notice`, `notices/email-sms` and `admin/call-script`.

Header notes:
- Every text message must end with the carrier-approved opt-out line 回复STOP退订, written exactly so (STOP in capital Latin letters, no space, no punctuation after it). It counts toward the message limit. It replaces the English "Reply STOP to opt out".
- Links in text messages use the short domain exactly as in the English (fwr.example/zh); do not lengthen them.

## 1. Counting rules

1.1 Characters (email and text messages). Every character counts as one: Chinese characters, Latin letters, digits, punctuation marks (full-width or half-width), symbols and spaces. A placeholder counts as written, braces included, so `{unique_id}` counts as 11. Line breaks are not allowed in any field.

1.2 Width units (postcard and call-centre script). Chinese characters, full-width punctuation and Chinese quotation marks count 1. Printable ASCII characters (Latin letters, digits, ASCII punctuation, %, / and the like) and spaces count ½. Line breaks count nothing; do not add them except in the `Return` box, which is copied.

1.3 Example under 1.2: `请于2031年5月6日前寄回` counts 11: 请于 (2), 2031 (2), 年 (1), 5 (½), 月 (1), 6 (½), 日前寄回 (4). Under 1.1 the same text counts 14.

## 2. Postcard (`postcard-notice.zh-CN.pptx`)

2.1 Two slides: slide 1 the address side, slide 2 the summary side, with the same named boxes as the English. Box sizes and type are fixed by the Court-approved layout; the mail house cannot shrink type below 9 points.

2.2 Limits, in width units under 1.2:

| Slide | Box | Limit (width units) |
|---|---|---|
| 1 | `Header` | 22 |
| 1 | `Teaser` | 43 |
| 1 | `IdLabel` | 21 |
| 2 | `Title` | 30 |
| 2 | `Who` | 60 |
| 2 | `Benefits` | 92 |
| 2 | `Claim` | 59 |
| 2 | `Exclude` | 61 |
| 2 | `Object` | 46 |
| 2 | `Nothing` | 38 |
| 2 | `Hearing` | 76 |
| 2 | `Contact` | 71 |

2.3 `Return` is the return address: copy it exactly, with its line breaks. It has no limit.

## 3. Email (`email-sms.zh-CN.json`, items with `channel` email)

3.1 The email template is the Court-approved summary layout. The subject shows in full in the inbox list only up to its limit; the preheader is the grey line after it; each body paragraph sits in a fixed panel of the mobile layout and is cut at its limit.

3.2 Limits, in characters under 1.1:

| Message | `subject` | `preheader` | `body` paragraphs 1-5 (each) |
|---|---|---|---|
| `EM-1` | 32 | 30 | 91 / 78 / 106 / 83 / 112 |
| `EM-2` | 32 | 32 | 65 / 78 / 96 / 83 / 112 |
| `EM-3` | 32 | 28 | 82 / 74 / 88 / 70 |

## 4. Text messages (`email-sms.zh-CN.json`, items with `channel` sms)

4.1 Chinese text messages are sent as UCS-2: one segment holds 70 characters under 1.1, and a message of two segments holds 134. The notice plan the Court approved budgets each message to the number of segments below; a message over its budget is not sent.

| Message | Segments | Limit (characters) |
|---|---|---|
| `SMS-1` | 2 | 134 |
| `SMS-2` | 2 | 134 |
| `SMS-3` | 2 | 134 |
| `SMS-4` | 2 | 134 |

## 5. Call-centre script (`call-script.zh-CN.xlsx`)

5.1 Sheet `Script`, title in A1, subtitle in A2, header in row 3, one line per row from row 4, every cell in the same position as in the English workbook. Columns A and E are copied.

5.2 Column C (agent line) is shown on the agents' call screen in a two-line panel whose width the call-centre system sets line by line from the time the English line takes to read. Column E of each row gives that line's limit in width units under 1.2. Columns B and D have no limit.
