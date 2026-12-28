# Channel specification: push alerts, social cards, newsletter and video subtitles

**From:** Qichuan Evening Post digital desk
**Edition:** 1 September 2026
**Applies to:** the English text of push alerts in the app, social cards, the morning newsletter and the subtitles burned into our videos.

**Note.** Readers write to the app’s help desk asking whom to appeal to when they are fined. So every push body, card body and newsletter summary that states a fine, a warning or an impounding names the body that imposes it, even where the Chinese leaves it to the context.

## 1. Counting rule

Every Unicode character counts 1: letters, digits, spaces (including no-break and narrow spaces), punctuation, quotation marks, apostrophes, dashes, brackets and symbols. Line breaks are not allowed in any field or cell named here; a subtitle cue’s two lines are counted without the line break. Emoji are not allowed. A unit at its limit fits; one character more does not.

## 2. Push alerts (`desk/push-alerts`)

| Field | Limit | Why |
|---|---|---|
| `title` | 90 | The lock screen shows one line of title and cuts the rest. |
| `body` | 280 | The push gateway rejects a body over its limit. |

## 3. Social cards (`desk/social-cards`)

The layout tool fits each card’s headline (column E) and body (column F) to its template and writes the resulting limits in columns G and H of the card workbook; the card cuts any text beyond them.

## 4. Newsletter (`desk/newsletter`)

The morning newsletter has fixed slots. The layout tool writes each item’s slot and its two limits into the front matter (`headline_max`, `summary_max`); the template drops any headline or summary over its limit.

Each item is a level-two heading with its item ID (`## N1`), then a line `**Headline:** …` and a line `**Summary:** …`. Translate the headline and the summary; keep the item IDs, the order and every front matter key and value, except `lang` (`en`) and `newsletter`, which is `Qichuan Evening Post Morning Read` in English.

## 5. Video subtitles (`desk/briefing`)

- Keep every cue’s number, start and end; do not merge, split, add or drop cues.
- At most 2 lines per cue and 42 characters per line.
- Reading speed: at most 17 characters per second (all characters of the cue’s lines, spaces included, divided by its duration, end minus start, in seconds).
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, status, source, condition and actor stays within that sentence’s cues.
- No speaker labels and no bracketed notes such as [music] or (laughs); the video shows each speaker’s name and role on screen.
