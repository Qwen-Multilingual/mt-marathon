# Digital desk specification: push alerts, newsletter, social cards and photo galleries

Langang Evening News, English Edition — digital desk. Applies to `alerts-and-cards.en.json`, the English version of the Chinese desk's file `alerts-and-cards.zh-CN.json`, and to `photo-captions.en.json`, the English version of the gallery file `photo-captions.zh-CN.json`.

## File

- One English item for every Chinese item, in the same order, with the same `id`, `type` and `sent` values. `sent` is the scheduler's record of the Chinese send time: copy it unchanged.
- Translate only the text fields: `text` (push); `headline` and `body` (newsletter); `title`, `body` and `source` (card). Translate the top-level `package` and `desk` labels too. Add no other fields.
- UTF-8 JSON, plain text: no Markdown, emoji, hashtags or links.

## Hard limits

Characters are counted as Python counts them (`len()` on the string): every letter, digit, space and punctuation mark counts one. The publishing tools reject anything longer.

| Type | Field | Limit |
|---|---|---|
| push | `text` | 240 |
| newsletter | `headline` | 72 |
| newsletter | `body` | 700 |
| card | `title` | 40 |
| card | `body` | 260 |
| card | `source` | 100 |

## Labels

A push alert opens with its label, then a space, a vertical bar and a space: 深度 → `In depth | `, 报告 → `Report | `.

## Condense the words, not the news

The limits are tight on purpose: English runs longer than Chinese. Shorten by cutting words, never content. Every fact, figure and date, every qualifier ("about", "reportedly", "some workers"), every attribution, and the procedural status of every person and body (detained, recommended for referral, recommended for sanctions and so on) must survive in the item that carries it. Nothing may be added. The style sheet applies in full, including its figures update rule and its legal-status table. The names sheet's short forms are there to save space.

## Photo galleries

The app shows a gallery one photo at a time, with the caption in a panel under the photo. The panel is sized to the space each orientation leaves below the photo on the smallest phone we support: a portrait photo fills more of the screen and leaves less room. The content system rejects a caption or credit that would overflow its panel. Readers can share a single photo with its caption.

- Same file shape as the Chinese: the top-level `gallery` (translated) and `published` (copied), and one entry in `photos` for each Chinese photo, in the same order, with the same `id`, `file` and `orientation`; translate `caption` and `credit`. Plain text, no line breaks.
- Limits, counted as above (`len()`; every character, space and punctuation mark counts one):

| `orientation` | `caption` | `credit` |
|---|---|---|
| landscape | 340 | 70 |
| portrait | 270 | 70 |

- Credits take these forms, and nothing else goes in the `credit` field:

| Chinese | English |
|---|---|
| 本报记者 X 摄 | `Photo: X/Langang Evening News` (X as on the names sheet) |
| (a body)供图 | `Photo: ` followed by the body's full English name on the names sheet |
| 受访者供图 | `Photo: courtesy of interviewee` |

- A caption is condensed under the same rule as the items above: the words, not the news.
