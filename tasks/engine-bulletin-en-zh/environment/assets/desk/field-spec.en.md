# Field specification: Chinese text in the maintenance information system, alerts, cards and subtitles

**Zhulan Aero Engine Maintenance Co., Ltd.** · Maintenance Information Systems and Technical Documentation · Version 3.1, July 2026
**Applies to:** the Chinese task cards and parts and tooling lists that the maintenance information system (MIS) imports, the alerts sent through the alert gateway, quick-reference cards and training-video subtitles. The handbook applies in full inside every limit.

**Note.** The MIS prints a stamp box for the authorised inspector beside every task-card step whose Chinese Action begins with 【必检】, and only beside those. Every Action whose English begins with "RII:" therefore begins in Chinese with 【必检】 in place of "RII:"; no other Action does.

## 1. Counting rule

All limits are in units. Chinese characters, full-width punctuation (，。；：、（）【】「」), Chinese quotation marks, the middle dot (·), ～, ≤, ≥, ° and every other character outside printable ASCII count 1 unit each. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as - / . % and ASCII brackets) count ½ unit, and so does every space, of any kind. Line breaks are not allowed in any field named here. Add up the field; the total must not exceed its limit.

*Example:* `封圈P/N AB12-3，每件1只` is 封圈 (2) + `P/N` (1½) + space (½) + `AB12-3` (3) + ， (1) + 每件 (2) + `1` (½) + 只 (1) = 11½ units.

## 2. Task cards (`task-cards.zh-CN.xlsx`)

- Keep the workbook's sheets, in order, and every cell in its position. The MIS imports the sheet `Cards` by position and the sheet `Thresholds` by its first column.
- On `Cards`, the Card, Step and Sign cells are copied unchanged. Translate Action (column C), Caution (column D) and Ref (column F). The MIS sets each step's field capacity from the card layout and writes it in columns G (Action) and H (Caution); copy G and H unchanged. Ref holds at most 24 units.
- On `Thresholds`, the Item cells (column A) are translated in at most 10 units; the Requirement cells (column B) hold at most the units given in column D of the same row; Ref (column C) at most 24 units. Copy column D unchanged.
- The header rows are translated. The MIS cuts any field over its limit at the limit, without warning, so what comes last in a field is what the mechanic loses.

## 3. Parts and tooling list (`parts-tooling.zh-CN.xlsx`)

- Keep the sheets `Parts`, `Tooling` and `Consumables` and every cell in its position; P/N, tool numbers, codes, specifications and quantities are copied unchanged. The header rows are translated.
- Description cells hold at most 12 units. Remarks cells hold at most 34 units on `Parts` and 19 units on `Tooling` and `Consumables`: stores print them on the kit label and the tool tag.

## 4. Alerts (`alerts.zh-CN.json`)

- Keep the file's keys, the alerts in the same order, and in each alert the keys `id`, `channel`, `title` and `body`; copy `id` and `channel` unchanged.
- Fleet alerts (`channel` `fleet`) go to each operator's maintenance control as an SMS and an e-mail with the same text: `title` at most 20 units, `body` at most 88 units.
- Shop-floor alerts (`channel` `shop`) run on the screens in hangars 2 and 3: `title` at most 10 units, `body` at most 51 units.
- The gateway rejects an alert whose title or body runs over its limit.

## 5. Quick-reference card (`quick-card.zh-CN.pptx`)

The card is printed A5, both sides, and laminated for the engine stand. Keep both slides and every named box; do not add, merge, split or rename boxes, and do not move text from one box to another. Font sizes are fixed and text does not shrink to fit. Limits, in units:

| Slide | Box | Limit |
|---|---|---|
| 1 | Title | 15 |
| 1 | Applies | 52 |
| 1 | Initial | 56 |
| 1 | Repeat | 27 |
| 1 | Reject | 48 |
| 1 | Who | 35 |
| 2 | Title | 15 |
| 2 | Sets | 37 |
| 2 | Torque | 75 |
| 2 | Lube | 37 |
| 2 | RII | 42 |
| 2 | Release | 46 |
| 2 | Warning | 25 |

## 6. Training-video subtitles (`training-video.zh-CN.srt`)

- Keep every cue with its number, start and end.
- At most 2 lines per cue and 16 units per line. A cue holds no more than 5 units per second of its duration (a cue of 3.2 s holds at most 16 units).
- Subtitles give the speaker's words. Figures and units stay as the speaker says them, with no conversion and nothing added in brackets.
- A sentence that runs over several cues may be divided between them as Chinese word order needs; each cue must still read as part of that sentence.
