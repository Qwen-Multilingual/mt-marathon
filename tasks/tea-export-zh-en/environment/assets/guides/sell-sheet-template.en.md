# Qingya Tea UK: trade sell sheet template

Version 1.0, 30 September 2026. Owner: UK marketing, Qingya Tea UK Ltd, Bristol.

The trade sell sheet is a six-page A4 landscape PDF that we email to UK trade buyers (independent tea shops, delis,
farm shops and food halls) and print for trade fairs. It is laid out in our brand template: one slide per page, every
text in a named box. Our export script places each box by its name when it builds the PDF.

> **Header notes.** Every limit below is a hard limit, counted as in section 2. The template sets every box at a fixed
> size in our brand typeface, with no automatic shrinking, so that the pages print the same everywhere; when the PDF is
> exported, text beyond a box's limit runs out of the box and is cut off the page. A box at its limit fits; one
> character more does not. Slide notes are working notes for our own team and are never exported or printed.

## 1. Pages and boxes

| Page | Boxes |
|---|---|
| 1 Range | `Title`, `Intro`, `Callout` |
| 2 and 3 Products | `Title`; for each product card *n*: `Card n Name`, `Card n Notes`, `Card n Terms`; page 3 also `Callout` |
| 4 Ordering | `Title`, `Point 1` to `Point 5`, `Callout` |
| 5 Storage and display | `Title`, `Point 1` to `Point 4`, `Callout` |
| 6 Customer questions | `Title`, `Q1` to `Q5`, `A1` to `A5`, `Callout` |

Keep the page order and every box name exactly as they are; a renamed or missing box is left blank in the PDF.

## 2. Counting rule

- Count every character the box shows: letters, digits, spaces, punctuation and symbols such as £, ×, °, · and – count
  1 each.
- A line break inside a box counts 1. Spaces at the start or end of a box are trimmed by the export script and do not
  count.
- *Example:* `Elm Row · 12 × 40 g` counts 19.

## 3. Limits

| Box | Limit (characters) |
|---|---|
| `Title` | 64 |
| `Intro` | 600 |
| `Callout` | 150 |
| `Card n Name` | 44 |
| `Card n Notes` | 170 |
| `Card n Terms` | 94 |
| `Point n` | 150 |
| `Qn` | 66 |
| `An` | 174 |

`Card n Terms` sits at the foot of each card in 10 pt, the smallest size on the sheet; its limit is two full lines
of that size across the card.
