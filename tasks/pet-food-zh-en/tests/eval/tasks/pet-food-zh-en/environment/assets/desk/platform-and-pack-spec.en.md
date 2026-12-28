# English copy limits: Moorlark UK and EU 2027

**From:** Overseas Marketing, Moorlark Pet Foods (Ningbo) Co., Ltd., with Larchmere Pet Supplies Ltd (labelling)
**Applies to:** `listing-feed.en.json`, `pack-copy.en.xlsx`, `shelf-labels.en.xlsx`, `social-posts.en.json`, `retailer-deck.en.pptx` and `feeding-tables.en.xlsx`.

> **Header notes.** Every limit below is a hard limit, counted as in section 1. A unit at its limit fits; one character over does not. Corrimead rejects a whole listing if any one field is over its limit, so the product is not shown at all; the pack printer's artwork template cuts off text beyond the designer's capacity for the panel; the shelf-edge holder hides whatever does not fit its window; the scheduling tool will not publish a post over its `maxLen`; the deck template clips titles and callouts. Each listing `title` states the product's type of feed, `complete` or `complementary`, as in its `feed_type`. Corrimead's labelling review compares the two: a listing whose title does not state the same type of feed is taken down until it is corrected.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces (including no-break and thin spaces), punctuation and symbols such as %, ·, |, /, – and ≥.
- Zero-width characters (U+200B, U+FEFF) count 0.
- Limited fields never contain line breaks, except the two-line shelf-label windows (section 7).

*Example:* `Oslo · 3.2 kg` counts 13.

## 2. Corrimead listing feed

| Field | Limit |
|---|---|
| `title` | 200 |
| each of the 4 `bullets` | 180 |
| `suitability` | 290 |
| `feeding_note` | 260 |
| `analytical` | 175 |

Keep `product_id`, `feed_type`, `species`, `sizes` and `_meta` (except `locale`, which becomes `en-GB`) exactly as in the Chinese feed. Four bullets per item, in the source order.

## 3. Pack copy

Each copy cell's limit is the designer's capacity in its row (column F). Keep every ID, capacity, row and sheet position.

## 4. Social posts

Each post's limit is its own `maxLen`. Hashtags and spaces count. Keep `id`, `channel`, `status`, `published_at` and `maxLen`; translate `text`.

## 5. Retailer deck

| Shape | Limit |
|---|---|
| `Title` | 76 |
| `Callout` | 220 |
| `Body` and presenter notes | no limit |

## 6. Feeding tables

No character limits. Keep every sheet name and cell position exactly as in the Chinese workbook, and keep every number unless the corrections log changes it; translate the text cells.

## 7. Shelf-edge labels

Larchmere prints one shelf-edge strip per SKU, which pet shops slide into the holder on the shelf edge below the product. A strip has three windows (left, centre and right), and each copy cell in column F is one window. A window shows at most 2 lines of at most 40 characters each and does not wrap: a longer line is cut off at the frame, and a third line is hidden. Write each window as one or two lines, with a line break between them. Each line is counted as in section 1; the line break does not count, and spaces at the start or end of a line are not printed and do not count. Keep every ID, SKU, pack size, row and sheet position.
