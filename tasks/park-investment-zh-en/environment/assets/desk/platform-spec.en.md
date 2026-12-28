# Platform specification: English campaign copy, Ranzhou ETDZ 2027

**From:** Quillmoor Digital (web and media agency to the Investment Promotion Bureau), with the Bureau's events team
**Edition:** 2 September 2026
**Applies to:** `incentive-table.en.xlsx`, `web-tiles.en.json`, `ad-copy.en.json`, `roadshow-deck.en.pptx` and `promo-video.en.srt`.

> **Header note.** Chambers of commerce tell the Bureau that investors apply to each level of government separately and want to see at a glance who pays what. Every tile `body` and every LinkedIn `intro` that states the amount or rate of an incentive (a reward, subsidy or allowance, as a sum of money or a percentage) names in the same field who pays it: the Ranzhou ETDZ Administrative Committee, the Ranzhou Municipal Government or the Hunan Provincial Government (short forms as the glossary allows). The CMS review step checks this before a tile or LinkedIn ad goes live. Search ads are exempt: their fields are too short.

## 1. Counting rule

- Every Unicode character counts 1: letters, digits, spaces (including no-break and narrow no-break spaces), punctuation, quotation marks, apostrophes, dashes, brackets and symbols such as %, ², ≥, ≤ and /.
- No field or cell named here may contain a line break, except a subtitle cue's two lines (section 6). Emoji are not allowed.
- A unit at its limit fits; one character more does not.

*Example:* `Bay 4 · 2,400 m²` counts 16.

## 2. Incentives at a glance (`campaign/incentive-table`)

The site's "Incentives at a glance" widget renders the table row by row. Its layout tool has measured each row and written the row's limits into the workbook:

| Column | Content | Limit |
|---|---|---|
| B | Incentive | 70 |
| C | Who is eligible | 70 |
| D | Conditions | the value in column I of the same row |
| E | Support | the value in column J of the same row |
| F | Who pays | 50 |
| G | Basis | 50 |

Columns A (ID), I and J keep their values. Rows 1 and 2 (title and headers) are translated; they have no limit.

## 3. Web tiles (`campaign/web-tiles`)

Each tile slot on the site has its own template width, so each tile has its own `title_max` and `body_max`, written by the CMS from that slot's template. Translate `title`, `body` and `cta`; keep `id`, `slot`, `status`, `published_at` or `scheduled_at`, `title_max` and `body_max`; set `lang` to `en`. The tile template cuts any text beyond its limit.

## 4. Ads (`campaign/ad-copy`)

| Platform | Field | Limit |
|---|---|---|
| Search ads | `h1`, `h2`, `h3` (headlines) | 30 each |
| Search ads | `d1`, `d2` (descriptions) | 90 each |
| LinkedIn sponsored content | `headline` | 70 |
| LinkedIn sponsored content | `intro` (text shown before "see more") | 150 |

Both platforms reject an ad with any field over its limit. Keep `id`, `platform`, `status`, `running_since` or `scheduled_from`; set `lang` to `en`.

## 5. Roadshow deck (`campaign/roadshow-deck`)

| Shape | Limit |
|---|---|
| `Title` | 72 |
| `Key` (the shaded box on the right) | 200 |
| `Body` and presenter notes | no limit |

The template does not shrink text: anything beyond the limit runs off the box on the venue screens.

## 6. Video subtitles (`campaign/promo-video`)

- Keep every cue's number, start and end; do not merge, split, add or drop cues.
- At most 2 lines per cue and 42 characters per line.
- Reading speed: at most 17 characters per second (all characters of the cue's lines, spaces included, divided by the cue's duration, end minus start, in seconds).
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, condition and actor stays within that sentence's cues.
- No speaker labels and no bracketed notes such as [music].
