# Platform and pack specification: Chinese Stillroom copy

**From:** e-commerce and packaging, Brantmoor Home Appliances (Shanghai) Co., Ltd. Version 3, October 2026.
**Applies to:** the Chinese store listings and customer-service replies, carton panels and filter labels, the launch deck, the showroom film subtitles and the social posts. The claims sheet applies in full inside every limit.

## 1. Counting rule

All limits are in width units, the way our store back end, the carton artwork templates and the video player measure text. A Chinese character, a full-width punctuation mark or any other character outside the basic ASCII set (including ³, ², µ, ·, “ ” and dashes) counts 2. A Latin letter, a digit, an ASCII punctuation mark or symbol (such as % and /) and an ordinary space count 1. Line breaks are not counted. Add up the field; the total must not exceed the limit.

*Example:* `静音档：约33 dB` is 静音档 (6) + ： (2) + 约 (2) + `33 dB` (5) = 15 units.

## 2. Store listings and customer-service replies

`listing-fields.zh-CN.json` keeps the English file's structure: the same keys in the same order; `sku`, `model`, `platforms`, `id` and `topic` copied unchanged; `locale` set to `zh-CN`. Translate `store`, `title`, `mobile_title`, each bullet, `description` and each reply `text`. `description` is the detail-page text and has no limit.

| Field | Limit | Shown as |
|---|---|---|
| `title` | 100 | the product title on both platforms |
| `mobile_title` | 54 | the search card on phones |
| each of the four `bullets` | 60 | a selling-point line on the product page and in search results |
| `service_replies[].text` | 108 | a quick reply sent by our customer-service agents in the store chat |

A field over its limit is cut at the limit by the platform without warning. Bullets and quick replies are shown on their own, without the title.

## 3. Carton panels and filter labels

`carton-panels.zh-CN.xlsx` keeps the English workbook's sheet and cell positions. The Chinese copy goes in the Copy column in place of the English; the other columns may be translated. Each panel's artwork has a fixed text area at a fixed type size, so each panel has its own limit:

| Panel ID | Limit | Panel ID | Limit | Panel ID | Limit |
|---|---|---|---|---|---|
| P30-FR | 87 | P50-FR | 87 | P50P-FR | 94 |
| P30-PF | 134 | P50-PF | 137 | P50P-PF | 150 |
| P30-FC | 123 | P50-FC | 123 | P50P-FC | 122 |
| P30-SF | 139 | P50-SF | 139 | P50P-SF | 139 |
| P30-TP | 42 | P50-TP | 42 | P50P-TP | 42 |
| P30-QS | 115 | P50-QS | 115 | P50P-QS | 104 |
| P30-FL | 127 | P50-FL | 129 | P50P-FL | 130 |

Base (safety) panels go through the factory's compliance review, which accepts only these words for obligations: 须 for "must", 不得 for "must not", "do not" and "never", 应 for "should" (不应 for "should not") and 可 for "may". It rejects 请勿, 切勿 and 不要 on cartons.

## 4. Launch deck

The Chinese deck uses HQ's template unchanged: the same slides in the same order, each with the same named boxes (Title, Body, Callout, Footnote) and its speaker notes. Font sizes are fixed for the showroom screens and text does not shrink to fit. Do not add, merge, split or rename boxes, and do not move box text into the notes or into another box. A Body box keeps as many lines as the English Body; its limit counts all its lines together. Footnote boxes carry the claims sheet's short disclaimer exactly. Speaker notes have no limit and are translated in full.

| Slide | Title | Body | Callout | Footnote |
|---|---|---|---|---|
| 1 | 10 | 24 | 20 | — |
| 2 | 20 | 74 | — | — |
| 3 | 20 | 128 | — | — |
| 4 | 14 | 58 | 20 | 60 |
| 5 | 14 | 71 | 20 | 60 |
| 6 | 18 | 78 | 22 | 60 |
| 7 | 18 | 78 | 41 | — |
| 8 | 16 | 98 | — | — |
| 9 | 14 | 83 | 65 | — |
| 10 | 20 | 80 | 28 | — |
| 11 | 16 | 82 | — | — |
| 12 | 20 | 78 | 15 | — |
| 13 | 11 | 87 | 47 | — |
| 14 | 18 | 122 | — | — |
| 15 | 11 | 74 | — | — |
| 16 | 9 | 101 | 12 | — |
| 17 | 5 | 27 | 30 | — |

## 5. Showroom film subtitles

`showroom-film.zh-CN.srt` keeps every cue of the English file, with the same number, start and end. One line per cue, at most 46 units, and no more than 10 units per second of the cue's duration (a cue of 1.8 s holds at most 18 units). No brackets, translator's notes or explanations. A sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.

## 6. Social posts

Every post runs on Xiaohongshu, Weibo and Douyin, so the limits are those of the strictest of the three:

| Field | Limit | Shown as |
|---|---|---|
| `title` | 34 | the note title and the video cover text |
| `body` | 120 | the first screen of the post, without "more" |

`social-posts.zh-CN.json` keeps the English file's structure: the same top-level keys, the same posts in the same order, and in each post the same keys, with `id`, `platforms` and `scheduled_for` copied unchanged and `locale` set to `zh-CN`. Only `title` and `body` are translated.
