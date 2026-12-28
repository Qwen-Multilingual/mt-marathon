# English copy limits: Isleray UK and EU launch

**From:** Overseas Marketing operations, Xiamen Isleray Cosmetics Technology Co., Ltd.
**Applies to:** `listing-feed.en.json`, `pack-copy.en.xlsx`, `social-posts.en.json`, `distributor-deck.en.pptx` and `brand-film.en.srt`.

> **Header notes.** Every limit below is a hard limit, counted as in section 1. A unit at its limit fits; one character over does not. Lanterna Market rejects a whole listing if any one field is over its limit, so the product is not shown at all; the pack printer's artwork template clips text over the designer's capacity; the scheduling tool will not publish a post over its `maxLen`. On packs, write net content as the number, a space, `ml`, a space and the estimated sign ℮ (U+212E), for example `75 ml ℮`. In the feed, write `unit_price` as the pound sign, the price with two decimals, then ` per 100 ml`, for example `£31.50 per 100 ml`. Every listing `title` starts with the product's full English name from the glossary.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces (including no-break and thin spaces), punctuation and symbols such as £, +, ·, / and ℮.
- Zero-width characters (U+200B, U+FEFF) count 0.
- Limited fields never contain line breaks, except subtitle lines (section 5).

*Example:* `SPF15 · £9.99` counts 13.

## 2. Lanterna Market listing feed

| Field | Limit |
|---|---|
| `title` | 160 |
| each of the 5 `bullets` | 200 |
| `description` | 1,000 |
| `search_terms` | 180 |
| `warnings` | 190 |
| `unit_price` | 20 |
| `responsible_person` | 110 |

Keep `sku`, `gtin`, `price` and `_meta` (except `locale`, which becomes `en-GB`) exactly as in the Chinese feed. Five bullets per item, in the source order.

## 3. Pack copy

Each copy cell's limit is the designer's capacity in its row (column F). Keep every ID, capacity and row position.

## 4. Social posts

Each post's limit is its own `maxLen`. Hashtags, labels and spaces all count. Keep `id`, `channel`, `account`, `handle`, `status`, `published_at` and `maxLen`; translate `text`.

## 5. Distributor deck

| Shape | Limit |
|---|---|
| `Title` | 48 |
| `Callout` | 135 |
| `Body` and presenter notes | no limit |

## 6. Brand film subtitles

- Keep every cue's number and start and end times exactly as in the Chinese file. Do not merge, split, add or remove cues.
- At most 42 characters per line and 2 lines per cue.
- Reading speed at most 17 characters per second: the cue's characters (line breaks not counted) divided by its duration in seconds.
- A sentence spoken across several cues may be redistributed among those cues, but every fact, figure, condition, hedge and actor of the sentence stays in its cues. Shorten the wording, not the content. No speaker labels or notes.
