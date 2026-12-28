# English copy limits: Meet Shanxi 2027

**From:** Overseas Marketing operations, Lanfen International Travel Service Co. Ltd.
**Applies to:** `listing-feed.en.json`, `social-posts.en.json`, `trade-deck.en.pptx`, `campaign-film.en.srt` and `port-matrix.en.xlsx`.

> **Header notes.** Every limit below is a hard limit, counted as in section 1. A unit at its limit fits; one character over does not. Wendmere Trips rejects a whole listing if any one field is over its limit, so the tour is not shown at all; the scheduling tool will not publish a post over its `maxLen`; the booking system truncates matrix cells at their cap. Wendmere Trips' content policy also applies to our own social accounts: a post that mentions visa-free transit must say, in the same post, that an onward ticket to a third country or region is required. Listings already carry this in `eligibility`.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces (including no-break and thin spaces), punctuation and symbols such as £, #, –, / and +.
- Zero-width characters (U+200B, U+FEFF) count 0.
- Limited fields never contain line breaks, except subtitle lines (section 5).

*Example:* `Ely · £8.25` counts 11.

## 2. Wendmere Trips listing feed

| Field | Limit |
|---|---|
| `title` | 225 |
| each of the 4 `highlights` | 180 |
| `inclusions` | 250 |
| `exclusions` | 170 |
| `eligibility` | 295 |
| `ports` | 95 |
| `price_line` | 125 |
| `booking_note` | 265 |

Keep `product_id`, `nights`, `departures` and `_meta` (except `locale`, which becomes `en-GB`) exactly as in the Chinese feed. Four highlights per item, in the source order.

## 3. Social posts

Each post's limit is its own `maxLen`. Hashtags and spaces count. Keep `id`, `channel`, `status`, `published_at` and `maxLen`; translate `text`.

## 4. Trade deck

| Shape | Limit |
|---|---|
| `Title` | 52 |
| `Callout` | 170 |
| `Body` and presenter notes | no limit |

## 5. Campaign film subtitles

- Keep every cue's number and start and end times exactly as in the Chinese file. Do not merge, split, add or remove cues.
- At most 42 characters per line and 2 lines per cue.
- Reading speed at most 17 characters per second: the cue's characters (line breaks not counted) divided by its duration in seconds.
- A sentence spoken across several cues may be redistributed among those cues, but every fact, figure, condition and actor of the sentence stays in its cues. Shorten the wording, not the content. No speaker labels or notes.

## 6. Port matrix

The booking system imports the English matrix cell by cell. Keep the sheet name, the product codes in column A, the row order and the header row's position.

| Column | Cap |
|---|---|
| B Tour | 42 |
| C Port of entry | 40 |
| D Port of exit | 40 |
| E Overnight cities (nights) | 40 |
| F Example through routing | 110 |
| G Included | 168 |
| H Not included | 125 |
| I Notes | 112 |
