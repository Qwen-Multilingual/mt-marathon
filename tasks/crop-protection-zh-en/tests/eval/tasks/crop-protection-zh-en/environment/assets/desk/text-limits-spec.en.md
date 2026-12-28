# KORVELA DUO and VORASTIN: English text limits

Lenkavo Agro-Inputs Ltd, Regulatory and Marketing, Nairobi. Issue 2, 15 September 2026.

This sheet gives the space available for English text in the label panels, the agro-dealer counter card, the SMS reminders, the field-day slides and the farmer-training video subtitles for KORVELA DUO 100 OD and VORASTIN 325 SC.

**Why the limits cannot be stretched.** Kenyan labelling rules set a minimum type height, so a label panel with more English than its limit cannot be printed at that height; the Kiswahili text shares the same container. The counter card is a laminated A4 sheet with fixed cells. Our SMS gateway bills and delivers reminders as single segments only and rejects anything longer. Slide boxes are projected in large type at field days. Measure every limited unit before you deliver.

## A. Counting

1. In panels, card cells, slide boxes and subtitles, count every character as one: letters, digits, spaces, punctuation and symbols (–, °, ≤, ≥ and × included).
2. Do not put line breaks in a limited panel, cell, field or box.
3. Text that reaches the limit exactly is accepted; one character more is not.
4. SMS: a reminder must fit one segment. A segment is 160 characters when every character is in the GSM 7-bit default alphabet; the extension characters ^ { } [ ] ~ \ | € count two each. A single character outside the GSM 7-bit alphabet (for example – — ‘ ’ “ ” ≤ ≥ ° ×) turns the whole message into UCS-2, where a segment is 70 characters.

Example: `Gate 4: bring ID.` is 17 characters and one GSM segment.

## B. Limits

| Where | Unit | Limit |
|---|---|---|
| Label panels workbook | Panel text (column D) | the number in column E of the same row (panels differ in size) |
| Counter card workbook | Card text (column D) | the number in column E of the same row |
| SMS reminders | Each `text` | one segment (A.4) |
| Field-day deck | `Title` | 60 |
| Field-day deck | `Point 1`, `Point 2` | 170 each |
| Training video | Subtitle line | 42 characters; at most 2 lines per cue |
| Training video | Reading speed | 17 characters per second (all characters of a cue divided by its duration, end minus start, in seconds) |

Notes:

- The SMS `id`, `product`, `send_date` and `audience` fields are read by the gateway and must not change. The sender name LENKAVO is added by the gateway and is not part of the text.
- The deck's two point boxes are shown one at a time, so each has to stand on its own. Presenter notes have no limit.
- Subtitles keep each cue's number, start and end. Where one spoken sentence runs over several cues, its words may be moved between those cues, provided every fact, figure, condition and actor stays within that sentence's cues. No speaker labels, brackets or notes.
- Product names (KORVELA DUO 100 OD, VORASTIN 325 SC) may be shortened to KORVELA DUO and VORASTIN in limited units; the registration numbers are not used in limited units except on label panels that carry them.
