# Customer portal, app pushes, talking-point cards and webinar subtitles: English text limits

Xunlan Container Lines, Digital Channels. Version 4, 15 September 2026. Contact: Li Yan.

This sheet gives the space available for English text in the channels Digital Channels runs: notices on the customer portal, app pushes, the talking-point cards printed for the sales force, and burnt-in webinar subtitles.

**Why the limits are hard.** The portal and the app import notices and pushes from one JSON batch; a field over its limit is rejected, and the whole batch with it. Portal templates differ in size, so each notice and push carries its own limits. Talking points are printed on A5 cards with fixed cells that sales staff read out on calls. Webinar subtitles are burnt into the recording.

> **Clock times.** Our notices are read in many time zones. In portal notices and pushes, every clock time is followed by `Beijing time` (or `BJT`), unless the same field has already said so for that time.

## 1. Counting

1. Every character counts as one: letters, digits, spaces, punctuation and symbols (%, /, –, ≤ and ≥ included).
2. No line breaks inside a field or a cell.
3. Text that reaches the limit exactly is accepted; one character more is rejected.

Example: `Gate 7 closes 16:00 Beijing time.` counts 33.

## 2. Portal notices and pushes (`portal-notices` JSON)

| Item | Field | Limit |
|---|---|---|
| Notice | `title` | `title_max` of the same notice |
| Notice | `body` | `body_max` of the same notice |
| Push | `title` | `title_max` of the same push |
| Push | `body` | `body_max` of the same push |

- `id`, `status`, `published_at`, `sent_at`, `scheduled_at`, `template`, `title_max` and `body_max` are read by the importer and must not change; `lang` is `en`.
- The importer rejects unknown fields.

## 3. Talking-point cards (`talking-points` workbook)

| Column | Content | Limit |
|---|---|---|
| D | Talking point | the number in column F of the same row |
| E | Do not say | the number in column G of the same row |

Columns A, F and G are not translated. Every other text cell is.

## 4. Webinar subtitles

| Unit | Limit |
|---|---|
| Subtitle line | 42 characters |
| Lines per cue | 2 |
| Reading speed | 17 characters per second (all characters of a cue divided by its duration, end minus start, in seconds) |

- Cue numbers, start and end times stay exactly as in the Chinese file.
- Where one spoken sentence runs over several cues, its words may move between those cues, provided every fact, figure, condition and actor stays within that sentence's cues.
- No speaker labels, brackets or notes.
