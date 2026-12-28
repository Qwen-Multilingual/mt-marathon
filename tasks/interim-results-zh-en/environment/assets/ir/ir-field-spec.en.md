# IR platform field specification: interim results 2026

**Owner:** Investor Relations Department, Hunan Yuancen Precision Drive Co., Ltd.
**Version:** 2.1, 1 August 2026
**Applies to:** the English versions of the website and app tiles, the deck text boxes, the Q&A short answers and the results-video subtitles.

> **Header notes.** Tiles and deck text boxes are shown on their own: tiles on the website and app home screens and in syndicated news feeds, deck text boxes as cards on the webcast page. The reader sees no announcement around them. So in a tile or a deck box every amount and every growth rate states its period and, for profit and earnings per share, its basis; and every statement about the future says whose expectation, aim or plan it is. Q&A short answers appear under their question in the investor widget, and subtitles are burnt into the video. Limits are hard: the platform rejects an over-length tile, the webcast clips an over-length box, the widget truncates an over-length short answer without warning, and the video encoder rejects a cue that breaks a subtitle rule.

## 1. Counting rule

Every character counts 1: letters, digits, spaces, punctuation and symbols (%, $, –, ’ and so on). A text at its limit fits; one character over does not. Limited texts contain no line breaks, except subtitles (section 5).

*Example (not from this job):* `Board meets 4 Mar; AGM 9 May.` counts 29.

## 2. Tiles (`ir-tiles` JSON)

| Field | Tile size `S` | Tile size `M` | Tile size `L` |
|---|---|---|---|
| `title` | 38 | 54 | 58 |
| `body` | 132 | 198 | 228 |
| `cta` | 24 | 24 | 24 |

- Keys, tile order, `id`, `size`, `status` and `published_at` are imported as they are; the importer rejects a batch in which any of them differs from the Chinese file. `locale` is `en-HK`.
- `_comment` fields are never imported.
- A tile with `status` `published` is already live; the English site shows it as it was published.

## 3. Deck text boxes (`investor-deck` PPTX)

| Shape | Limit |
|---|---|
| `Title` | 64 |
| `Box 1`, `Box 2` | 175 each |
| Presenter notes | no limit |

The webcast takes each box by its shape name; keep the shape names and the slide order.

## 4. Q&A short answers (`investor-qa` Markdown)

| Text | Limit |
|---|---|
| Short answer (the text after `Short answer:` on its line) | 250 |
| Question and full answer | no limit |

The widget reads the line that begins `Short answer:` under each `### Qn.` heading; the label itself is not counted.

## 5. Subtitles (`results-video` SRT)

| Rule | Limit |
|---|---|
| Characters per line | 42 |
| Lines per cue | 2 |
| Reading speed | 17 characters per second, counting every character of the cue’s lines (the line break not counted) over the cue’s duration |

Cue numbers and timings are fixed by the video edit. A sentence may run over several cues, and words or figures may move between the cues of one sentence; a figure and its unit stay in the same cue.
