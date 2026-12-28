# Channel specification: push alerts, social cards, live page, newsletter, species card and video subtitles

**From:** Diancui News digital desk
**Edition:** 1 June 2026
**Applies to:** the English text of push alerts in the app, the app's live page, social cards, the morning newsletter, the species card on the site and the subtitles burned into our videos.

**Note.** The app sends English pushes to every reader in Yunnan who has the English edition, not only to readers in the county a story is about. Every push body and every card body that gives a case figure (a number of incidents or of people poisoned, seen, admitted, in critical condition or dead) names the county the figure is for.

## 1. Counting rule

Every Unicode character counts 1: letters, digits, spaces (including no-break and narrow spaces), punctuation, quotation marks, apostrophes, dashes, brackets and symbols. Line breaks are not allowed in any field or cell named here; a subtitle cue's two lines are counted without the line break. Emoji are not allowed. A unit at its limit fits; one character more does not.

## 2. Push alerts (`desk/push-alerts`)

| Field | Limit | Why |
|---|---|---|
| `title` | 75 | The lock screen shows one line of title and cuts the rest. |
| `body` | 225 | The push gateway rejects a body over its limit. |

## 3. Social cards (`desk/social-cards`)

The layout tool fits each card's headline (column E) and body (column F) to its template and image and writes the resulting limits in columns G and H of the card workbook; the card cuts any text beyond them.

## 4. Newsletter (`desk/newsletter`)

The morning newsletter has fixed slots. The layout tool writes each item's slot and its two limits into the front matter (`headline_max`, `summary_max`); the template drops any headline or summary over its limit.

Each item is a level-two heading with its item ID (`## N1`), then a line `**Headline:** …` and a line `**Summary:** …`. Translate the headline and the summary; keep the item IDs, the order and every front matter key and value, except `lang` (`en`) and `newsletter`, which is `Diancui Morning Brief` in English.

## 5. Species card (`desk/species-card`)

The species card is a table on our site. Column E (English name) has a limit of 40. Columns G (look-alikes) and H (advice) have the limits given in columns I and J of the same row. Column F (risk) takes one of these labels only, which the site colours by name:

| Chinese | English label |
|---|---|
| 剧毒 | Deadly |
| 有毒 | Poisonous |
| 须烧熟煮透 | Cook thoroughly |
| 可食 | Edible |

Columns A (ID), B (Chinese name, kept in Chinese characters), D (scientific name), I and J keep their values. Column C (local name) is given in pinyin.

## 6. Video subtitles (`desk/briefing-video`)

- Keep every cue's number, start and end; do not merge, split, add or drop cues.
- At most 2 lines per cue and 42 characters per line.
- Reading speed: at most 17 characters per second (all characters of the cue's lines, spaces included, divided by its duration, end minus start, in seconds).
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, status, source, condition and actor stays within that sentence's cues.
- No speaker labels and no bracketed notes such as [music] or (laughs); the video shows each speaker's name and role on screen. A scientific name in brackets after a species name (handbook section 13) is part of the subtitle text and is allowed.

## 7. Live page (`desk/live-updates`)

The app's live page on a running story shows its key points in a strip, one line each beside its time. A key point's `time` is the time the desk logged the key point, shown beside it whenever it is posted. The strip cuts any key point's `text` beyond 120 characters. Keep each key point's `id`, `time`, `status` and `published_at` or `scheduled_at`, and the file's `page`; translate the page `title` and each key point's `text`, and set `lang` to `en`.
