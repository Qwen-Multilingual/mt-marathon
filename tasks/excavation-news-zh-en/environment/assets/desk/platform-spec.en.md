# Platform specification: push alerts, social cards, explainer graphic and timeline module

**From:** Xiuchuan News digital desk, with the graphics desk
**Applies to:** the English text of push alerts and social cards in the English app, the boxes of the explainer graphic, and the cells of the site timeline, which the interactive timeline module reads.
**Note:** card kickers are fixed labels that the app styles by name; use only the labels in section 4, or the kicker is shown as plain text without its colour band. Timeline status cells are read by the module as labels (section 6); any other text in them is dropped.

## 1. Counting rule

Every Unicode character counts 1: letters, digits, spaces (including no-break and narrow spaces), punctuation, quotation marks, apostrophes, dashes, brackets, "~" and symbols such as ² or °. Line breaks are not allowed in any field or cell named in this specification, and emoji are not allowed.

## 2. Push alerts

| Field | Limit (characters) |
|---|---|
| `title` | 52 |
| `body` | 160 |

The push gateway rejects a field over its limit. A field at its limit fits.

## 3. Social cards

| Field | Limit (characters) |
|---|---|
| `headline` | 68 |
| `body` | 200 |

The card template cuts text beyond the limit.

## 4. Card kickers

| Chinese kicker | English kicker |
|---|---|
| 发现 | DISCOVERY |
| 数字 | IN FIGURES |
| 观点 | VIEWPOINT |
| 释疑 | Q&A |
| 接下来 | COMING UP |

## 5. Explainer graphic

Each box of the graphic has a fixed size. Column D of the graphic workbook gives each box's capacity in characters of English under the counting rule of section 1; a box over its capacity does not render. Column B (panel) is the box's label on the graphic and is translated; it has no limit.

## 6. Timeline module

| Column | Limit (characters) |
|---|---|
| When (时间) | 60 |
| Event (事项) | 100 |
| Note (备注) | 90 |

Status (状态) cells take one of these labels only:

| Chinese | English label |
|---|---|
| 已完成 | Completed |
| 进行中 | Under way |
| 计划 | Planned |
| 预计 | Expected |
| 初步 | Preliminary |
| 推测 | Hypothesis |
| 疑似 | Suspected |

## 7. Content

Every fact, figure, qualifier, condition, actor and status of a Chinese field must survive in its English field. If it does not fit, shorten the wording, never the content.
