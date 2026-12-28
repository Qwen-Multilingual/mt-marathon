# English text limits: TARVANE at Coldfield Equipment Expo 2027

**From:** Marketing, TARVANE Machinery Canada Inc. (Calgary), with the booth printer's template and our LinkedIn and CRM settings
**Issue:** 3, October 29, 2026
**Applies to:** `booth-panels.en.pptx`, `social-ads.en.json`, `spec-sheet.en.xlsx`, `product-video.en.srt` and the subject lines in `dealer-emails.en.md`.

> **Header notes.** Every limit below is a hard limit. The booth printer sets each text box at a fixed type size, and text beyond a box's capacity is cut off on the printed panel. LinkedIn truncates a sponsored ad's intro text after 150 characters behind "…see more", and our scheduler's template for company posts takes at most 460 characters, so that the whole post shows above the image. The spec sheet is printed as a grid in the dealer brochure, so a cell over its limit is cut. Subtitles are burned into the video. Our posts and ads also reach followers in the United States, so in `social-ads.en.json` every temperature is written in degrees Celsius followed by degrees Fahrenheit in brackets, rounded to a whole degree, for example `12 °C (54 °F)`.

## 1. Counting

1. Every character counts one: letters, digits, spaces (no-break and thin spaces included), punctuation and symbols such as °, ³, –, %, / and ·.
2. A text that reaches its limit exactly fits; one character more does not.
3. No line breaks inside a limited box, field or cell. Subtitle lines are counted one by one (section 5).

*Example:* `Gate B · 9 kW` counts 13.

## 2. Booth panels

Each slide of `booth-panels.en.pptx` is one printed panel with three text boxes. The panels are different widths, so each box has its own capacity:

| Panel | Headline | Body | Note |
|---|---|---|---|
| B1 | 42 | 168 | 81 |
| B2 | 40 | 147 | 74 |
| B3 | 28 | 124 | 108 |
| B4 | 20 | 106 | 91 |
| B5 | 35 | 132 | 48 |
| B6 | 28 | 140 | 83 |
| B7 | 39 | 162 | 87 |
| B8 | 26 | 164 | 117 |
| B9 | 45 | 148 | 139 |
| B10 | 19 | 171 | 117 |
| B11 | 30 | 184 | 76 |
| B12 | 28 | 210 | 116 |

Presenter notes are not printed and have no limit. Keep the slide order and the box names.

## 3. LinkedIn posts and sponsored ads

| Item | Field | Limit |
|---|---|---|
| Company post (`posts`) | `text` | 460 |
| Sponsored ad (`ads`) | `intro` | 150 |
| Sponsored ad (`ads`) | `headline` | 70 |
| Sponsored ad (`ads`) | `description` | 100 |

Keep `id`, `status`, `published_at`, `scheduled_at` and `start` exactly as in the Chinese file; they drive the scheduler.

## 4. Spec comparison sheet

| Column | Limit |
|---|---|
| B (item) | 40 |
| C, D and E (values) | the number in column G of the same row, for each cell |
| F (note) | the number in column H of the same row |

Keep columns A, G and H, the model headers and every row in place.

## 5. Subtitles

- At most 2 lines per cue and 42 characters per line.
- Reading speed: at most 17 characters per second (all characters of a cue, spaces included, divided by its duration in seconds).
- Keep every cue's number, start and end. Where one sentence runs over several cues, its words may move between those cues, provided every fact, figure, condition and actor stays within that sentence's cues.
- No speaker labels, brackets for sound or notes.

## 6. Dealer emails

The text after `Subject:` goes into our CRM's subject field: at most 70 characters. The email bodies have no limit.
