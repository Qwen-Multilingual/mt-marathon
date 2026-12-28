# Halcey HC-26 and HR-36: English text limits

Product Design, Ningbo Yunao Juvenile Products Co., Ltd. Issue 4, 2 September 2026.

This sheet gives the space available for English text on the HC-26 infant carrier set and the HR-36 rotating seat: seat labels and warning panels, the Halcey Fit Guide app, the quick-fit card, the vehicle fit list, the store training deck and the fitting video subtitles.

**Why the limits cannot be stretched.** Our distributor only accepts labels and warning panels printed at its minimum type height, so a panel with more text than its limit cannot be produced. The app's import tool truncates any string longer than its `maxLen`, silently. The quick-fit card is a fixed two-sided layout, and the fit list is reproduced in the instructions and in a fixed-width table on the distributor's website. Measure every limited unit before you deliver.

## A. Counting

1. Count every character as one: letters, digits, spaces, punctuation and symbols (–, °, ≤ and ✓ included).
2. Count a placeholder in braces (`{cm}`, `{kg}`, `{days}`) as three, whatever is inside the braces: the app keeps three characters free for the value.
3. Do not put line breaks in a limited cell, field or box.
4. Text that reaches the limit exactly is accepted; one character more is not.

Example: `Tray {x} closed.` is 16 (13 for the text, spaces and punctuation, 3 for the placeholder).

## B. Limits

| Where | Unit | Limit |
|---|---|---|
| Labels workbook, sheet 1 | Panel text (column D) | the number in column E of the same row (panels differ in width) |
| App strings | Each string | its `maxLen` in the source file |
| Quick-fit card | Heading row on each side | 100 |
| Quick-fit card | Step name (left column) | 18 |
| Quick-fit card | Step text (right column) | 195 |
| Vehicle fit list | Note (column G) | 100 |
| Store training deck | `Title` | 60 |
| Store training deck | `Point 1`, `Point 2` | 195 each |
| Fitting video | Subtitle line | 42 characters; at most 2 lines per cue |
| Fitting video | Reading speed | 17 characters per second (all characters of a cue divided by its duration, end minus start, in seconds) |

Notes:

- App keys beginning with `reminder.` are push notifications. They are read on the phone's lock screen, without the rest of the app.
- In the fit list, columns A to F (make, model, years, seating position, HB-26, HR-36) keep their values; the codes ✓, ✗ and S stay as they are. The legend rows above the table have no limit.
- The deck's two point boxes are shown one at a time, so each has to stand on its own. Presenter notes have no limit.
- Subtitles keep each cue's number, start and end. Where one spoken sentence runs over several cues, its words may be moved between those cues, provided every fact, figure, condition and actor stays within that sentence's cues. No speaker labels, brackets or notes.

## C. Moulded markings

The words moulded into the seat (labels workbook, sheet 2) are part of the mould. They have no limit and are not changed.
