# Formats specification: pushes, social cards, the newsletter and subtitles

**From:** the digital desk and the video desk, Huaying Daily · Version 3, August 2026
**Applies to:** the Chinese versions of `newsroom/push-alerts.en.json`, `newsroom/social-cards.en.xlsx`, `newsroom/newsletter.en.md` and `newsroom/press-briefing.en.srt`. The Chinese edition handbook applies in full inside every limit.

## 1. Counting rule

All limits are in units. Every character counts 1 unit: Chinese characters, full-width punctuation, Chinese quotation marks and corner brackets (「」), ≥, ≤, ~, °, ％, the middle dot (·), dashes and every other character outside printable ASCII. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as % and /) count ½ unit, and so does every space, of any kind. Line breaks are not counted. Add up the field; the total must not exceed the limit.

*Example:* `渡口B站周四停用，改用7号` is 渡口 (2) + `B` (½) + 站周四停用 (5) + ， (1) + 改用 (2) + `7` (½) + 号 (1) = 12 units.

## 2. Push alerts

> Lock screens show a push title without its body, and many readers never open the body. A push title that gives a forecast probability also gives its magnitude threshold and its time window.

- `push-alerts.zh-CN.json` keeps the English file's top-level keys (except `_comment`, which is not delivered) and the same pushes in the same order. In each push keep the keys `id`, `sent`, `channel`, `title` and `body`; `id`, `sent` and `channel` are copied unchanged. Set `locale` to `zh-CN`.
- `title`: at most 18 units. `body`: at most 60 units. One line each: no line breaks, links or emoji.
- The push gateway rejects a push whose title or body runs over.

## 3. Social cards

- `social-cards.zh-CN.xlsx` keeps the English workbook's sheet `Cards`, its header row and every cell position. Columns A (ID), B (Channel) and F (Published) are copied unchanged; the header row is translated.
- Each card is a fixed-size image built from its row: Headline (column C) at most 16 units, Body (column D) at most 52 units, Source (column E) at most 12 units. The card generator rejects a row whose field runs over.

## 4. Evening newsletter

The newsletter goes out by email at 6 p.m. Mail apps show the subject line and, beside or under it, the preheader; each item appears as a headline and a blurb in a fixed slot.

- `newsletter.zh-CN.md` keeps the English file's layout: the `Subject:` and `Preheader:` lines; the greeting; one `###` item per English item, each with its headline in the heading and its blurb in the paragraph under it; the sign-off.
- `Subject:` at most 20 units. `Preheader:` at most 40 units. Item headline at most 18 units.
- Item blurbs sit in fixed boxes beside the item's picture, one paragraph each, and the boxes differ in width with the picture's shape. Limits in units, by the item's position in the newsletter:

| Item | 1 | 2 | 3 | 4 | 5 | 6 |
|---|---|---|---|---|---|---|
| Blurb | 68 | 72 | 64 | 70 | 64 | 66 |

- The mail system cuts a subject, a preheader or a blurb at its limit without warning.
- The greeting and the sign-off have no limit.

## 5. Subtitles

- `press-briefing.zh-CN.srt` keeps every numbered cue of the English file from cue 1, with the same number, start and end. Cue 0, where a file has one, is the video desk's slate and is not delivered.
- Our subtitles are burned into the picture, and many of our viewers are older readers watching on phones: a longer line or a faster cue cannot be read before it changes, and the video desk's subtitle tool rejects it. At most two lines per cue and at most 16 units per line. A cue holds no more than 5 units per second of its duration (a cue of 3.2 s holds at most 16 units).
- Subtitles give the speakers' words, as the handbook sets out; nothing in brackets, no translator's notes.
- A sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.
