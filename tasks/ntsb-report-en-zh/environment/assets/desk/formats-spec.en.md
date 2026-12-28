# Formats specification: pushes, cards, explainer graphics, timelines and subtitles

**From:** the digital desk and the graphics desk, Qianlan News · Version 4, August 2026
**Applies to:** the Chinese versions of the bureau's push alerts, social cards, explainer graphics, timelines and video subtitles. The desk handbook applies in full inside every limit.

## 1. Counting rule

All limits are in units. Every character counts 1 unit: Chinese characters, full-width punctuation, Chinese quotation marks, °, ％, the middle dot (·), dashes and every other character outside printable ASCII. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as % and /) count ½ unit, and so does every space, of any kind. Line breaks are not counted. Add up the field; the total must not exceed the limit.

*Example:* `风速7节，阵风15节` is 风速 (2) + `7` (½) + 节 (1) + ， (1) + 阵风 (2) + `15` (1) + 节 (1) = 8½ units.

## 2. Push alerts

> Android lock screens show a push title without its body. A push title that reports a finding, a figure or a claim names its source in the title itself (the NTSB, the airline, the airport).

- `push-alerts.zh-CN.json` keeps the English file's keys, the same pushes in the same order, and in each push the keys `id`, `sent`, `title` and `body`. `id` and `sent` are copied unchanged; set `locale` to `zh-CN`. The `desk` and `story` fields are system labels: copy them unchanged.
- `title`: at most 15 units. `body`: at most 50 units. One line each: no line breaks, links or emoji.
- The push gateway rejects a push whose title or body runs over.

## 3. Social cards

- `social-cards.zh-CN.json` keeps the English file's keys, the same cards in the same order, and in each card the same keys. `id` is copied unchanged; set `locale` to `zh-CN`; `desk` and `story` are copied unchanged.
- Each card is a fixed-size image: `headline` at most 15 units, `body` at most 54 units, `source` at most 14 units. The card generator rejects a card whose field runs over.

## 4. Explainer graphic

The Chinese graphic uses the bureau's template unchanged: the same slides in the same order, each with the same named boxes (Title, Label1, Label2, Label3, Body, Status). Font sizes are fixed for the app's graphic module and text does not shrink to fit. Do not add, merge, split or rename boxes, and do not move text into another box or into the notes. The notes hold each panel's source line, printed under the panel; they have no limit.

Each box is sized for its slide. Limits in units; a dash means the slide has no such box.

| Slide | Title | Label1 | Label2 | Label3 | Body | Status |
|---|---|---|---|---|---|---|
| 1 | 14 | — | — | — | 61 | 29 |
| 2 | 14 | 30 | 28 | 25 | 37 | — |
| 3 | 14 | 23 | 14 | 25 | 28 | — |
| 4 | 14 | 22 | 20 | 17 | 40 | — |
| 5 | 14 | 21 | 27 | 27 | 24 | — |
| 6 | 14 | 23 | 26 | 22 | — | 12 |

## 5. Timelines

- `timeline.zh-CN.xlsx` keeps the English workbook's sheets, in order, and the position of every cell. The header row is translated.
- On the `Timeline` sheet, the Date, Local time and UTC cells are copied unchanged. Event cells hold at most 33 units and Source cells at most 12 units: the app's timeline module sets each on one line and cuts the rest. The `Notes` sheet has no limit.

## 6. Subtitles

- `briefing-excerpt.zh-CN.srt` keeps every cue of the English file, with the same number, start and end.
- At most two lines per cue and at most 16 units per line. A cue holds no more than 5 units per second of its duration (a cue of 3.6 s holds at most 18 units).
- Subtitles give the speakers' words. Figures and units stay as the speaker gives them (英尺, 节, 海里, 小时), with no conversion, and nothing in brackets.
- A sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.
