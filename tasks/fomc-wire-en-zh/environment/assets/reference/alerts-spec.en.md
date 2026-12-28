# Alerts specification: flashes, app push and Weibo

**From:** the Chinese Service digital desk, Larchgate Wire
**Applies to:** `alerts.zh-CN.json`, the Chinese version of the desk's `alerts.en.json`, and (section 5) the factbox, app tiles, chart captions and quote cards. The style sheet applies in full.

## 1. File

- UTF-8 JSON, one object with exactly the keys of the English file. Set `locale` to `zh-CN`.
- One Chinese alert for each English alert, in the same order, with the same `id`, `type` and `sent`. `sent` is the scheduler's record: copy it unchanged.
- Translate the text fields only: `text` (flash, Weibo); `title` and `body` (push). Each is one line of plain text: no line breaks, Markdown, emoji or added links.
- Keep every placeholder (`{name}`) exactly as written. The platform replaces it with the link.
- Every Weibo post opens with our hashtag, which in Chinese is `#美联储观察#`, followed by one space.

## 2. Hard limits

The terminals, the app and Weibo cut anything longer, or reject it.

| Type | Field | Limit (units) |
|---|---|---|
| flash | `text` | 26 |
| push | `title` | 13 |
| push | `body` | 55 |
| weibo | `text` | 88 |

**Counting.** An ASCII character (U+0020 to U+007E: Latin letters, digits, ASCII punctuation and the space) counts ½ unit. Every other character counts 1 unit: Chinese characters, full-width punctuation, Chinese quotation marks, ％ and the like. Add up the field and round up to a whole unit. Placeholders count as written.

*Example:* `英国央行：基准利率降至2.00%` is 10 Chinese characters and one full-width colon (11 units) plus `2.00%` (5 × ½ = 2.5 units): 13.5, so 14 units.

## 3. What must survive

Shorten the wording, never the content. In every alert:

- each figure keeps its value, its unit and its qualifier (about, likely, more than);
- each statement keeps its speaker and its status: what the Fed decided, what the statement said, what policymakers project, what the chair thinks, believes or would not say, and what an analyst expects;
- a condition stays with what it conditions;
- a quotation keeps its quotation marks.

## 4. Other platforms

Sections 1–3 were written for the alert feeds. The factbox, the app tiles, the chart captions and the quote cards (section 5) are built by the same digital and graphics desks: the counting rule of section 2 and the rules of section 3 apply to every field they translate, and each file keeps the English file's keys, ids and order, with `locale` set to `zh-CN` (fields that hold notes: see the desk handbook, section 1).

## 5. Factbox, app tiles, chart captions and quote cards

All limits are in units under the counting rule of section 2. Fields marked *copied* are copied unchanged.

**Factbox** (`rates-box.zh-CN.json`). The "rates at a glance" box sits beside the story on terminals and in the app, in a fixed grid; a cell that runs over is cut at the column edge.

| Field | Limit |
|---|---|
| `box` | 10 |
| `label` | 10 |
| `decided_by` | 10 |
| `note` | 28 |
| `new`, `previous`, `effective`, `as_of` | *copied* |

**App tiles** (`app-tiles.zh-CN.json`). The home-screen and lock-screen widgets show one line of headline and one line of dek at a fixed width; the operating system truncates anything longer with an ellipsis.

| Field | Limit |
|---|---|
| `widget` | 6 |
| `headline` | 12 |
| `dek` | 22 |

**Chart captions** (`chart-captions.zh-CN.json`). The chart module prints the title above the chart and the caption below it; the alt text is read aloud by screen readers, and the module's accessibility check rejects longer alt text.

| Field | Limit |
|---|---|
| `title` | 16 |
| `caption` | 44 |
| `alt_text` | 90 |
| `source` | *copied* (the module renders the credit line itself) |

**Quote cards** (`quote-cards.zh-CN.json`). Each card is a fixed-size image for the app and our social accounts: the quote in large type on two lines, then the speaker and the context on one line each. The image generator rejects a card whose field runs over.

| Field | Limit |
|---|---|
| `title` | 12 |
| `quote` | 30 |
| `speaker` | 8 |
| `context` | 22 |

The template prints the quotation marks around the quote itself: `quote` carries no quotation marks of its own. Words left out inside a quote are marked with an ellipsis, as the style sheet sets out.
