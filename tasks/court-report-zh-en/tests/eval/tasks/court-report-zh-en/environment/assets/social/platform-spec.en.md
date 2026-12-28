# Platform specification: push alerts and social cards, English app

**From:** Yuanchuan Daily digital desk
**Applies to:** `title` and `body` of push alerts and `kicker`, `headline` and `body` of social cards in the English app.
**Note:** card kickers are fixed labels that the app styles by name. Use only the labels in section 4; any other kicker is shown as plain text without its colour band.

## 1. Counting rule

Every Unicode character counts 1: letters, digits, spaces, punctuation, quotation marks, apostrophes, dashes and symbols such as ³. Line breaks and emoji are not allowed in any field.

## 2. Limits

| Channel | Field | Limit (characters) |
|---|---|---|
| push | `title` | 44 |
| push | `body` | 124 |
| card | `headline` | 48 |
| card | `body` | 128 |

A field at its limit fits; one character over is rejected by the push service or cut off on the card.

## 3. Money and units

- Money: CNY, a space, then the figure. A million or more: millions with up to four decimals and “m”, never rounded (CNY 7.25m). Below a million: thousands with “k” (CNY 480k).
- Tonnes may be written “t”, cubic metres “m³”.

## 4. Card kickers

| Chinese kicker | English kicker |
|---|---|
| 突发 | BREAKING |
| 判决 | JUDGMENT |
| 数说 | BY THE NUMBERS |
| 声音 | VOICES |
| 解读 | EXPLAINER |
| 回顾 | LOOKING BACK |
| 现场 | ON THE SCENE |

## 5. Content

Every fact, figure, condition and actor of a Chinese field must survive in its English field. If it does not fit, shorten the wording, never the content.
