# Print and screen specification: receiving card, receiving log and briefing deck

Ostrel Bay Seafoods, Inc. · Supplier Quality, agreed with Qiaolan's print shop · Version 1.4, October 2026
Applies to `receiving-card.zh-CN.pptx`, `receiving-log.zh-CN.xlsx` and `supplier-briefing.zh-CN.pptx`. Font sizes are fixed; text never shrinks to fit, and text that does not fit is cut off on the printed card, the printed form and the shared screen.

## 1. Counting rule

All limits are in width units. Every character counts 1 unit, including Chinese characters, full-width punctuation, Chinese quotation marks and corner brackets, ℃, °, −, × and the middle dot. Printable ASCII characters (Latin letters, digits, ASCII punctuation and symbols such as % and /) count ½ unit, and so does every space. Line breaks are not counted. Add up the box or cell; the total must not exceed its limit.

*Example:* `每箱≤8 kg，见表B` is 每箱 (2) + ≤ (1) + `8 kg` (2) + ， (1) + 见表 (2) + `B` (½) = 8½ units.

## 2. Receiving card (`receiving-card.zh-CN.pptx`)

2.1 One A5 card with the named boxes of the English card, each at its fixed position and size. Do not add, merge, split or rename boxes.

2.2 Receiving staff read one box at a time while they work, often in gloves at the dock. Each box must still say who acts wherever its English does, and keep every figure, condition and exception of its English.

2.3 Limits:

| Box | Limit (units) |
|---|---|
| `Title` | 17 |
| `Who` | 31 |
| `Chilled` | 36 |
| `Frozen` | 38 |
| `Measure` | 36 |
| `Record` | 31 |
| `Over` | 43 |
| `Thermometer` | 39 |

## 3. Receiving log (`receiving-log.zh-CN.xlsx`)

3.1 Printed A4 landscape on pre-cut forms: the sheet `RL-02` on the front and the sheet `Instructions` on the back, with every text cell in the same position as in the English template and the same blank rows for entries. Column widths are fixed.

3.2 Limits:

| Cell | English | Limit (units) |
|---|---|---|
| `RL-02!A1` | Raw-material receiving and temperature log: whole yellowfin | 19 |
| `RL-02!A2` | Form RL-02 · Revision 2026-1 · Shenjiamen plant · In use from 1 December 2026 | 31 |
| `RL-02!A3` | Receiving staff measure chilled and frozen fish and record; QA, not the receiving supervisor, checks and signs every raw-material lot before it leaves the dock. | 37 |
| `RL-02!A4` | Chilled fish: accept the lot only if every fish measured is 4.4 °C or below at the core and fully iced, and QA has passed it for decomposition. | 43 |
| `RL-02!A5` | Frozen fish: accept only at −18 °C or colder at the core, with the vessel's freezing record for the trip, checked by QA before unloading. | 39 |
| `RL-02!A6` | Measure at least 12 fish per raw-material lot with a checked probe: the largest first, then any fish that looks poorly iced. | 36 |
| `RL-02!A8` | Date | 3 |
| `RL-02!B8` | Time unloaded | 5 |
| `RL-02!C8` | Vessel | 3 |
| `RL-02!D8` | Raw-material lot | 5 |
| `RL-02!E8` | Chilled / frozen | 5 |
| `RL-02!F8` | Hours since death | 7 |
| `RL-02!G8` | Fish measured | 5 |
| `RL-02!H8` | Highest core °C | 10 |
| `RL-02!I8` | Ice OK? (Y/N) | 9 |
| `RL-02!J8` | Fish showing decomposition | 7 |
| `RL-02!K8` | Decision code | 5 |
| `RL-02!L8` | Receiver | 4 |
| `RL-02!M8` | QA signature | 4 |
| `RL-02!A22` | Decision codes: ACC accept · HLD hold for QA · REJ reject. Only QA may release a lot coded HLD, and signs the change. | 46 |
| `RL-02!A23` | If any fish measured is over the limit, the receiver holds the whole lot and calls QA at once; never sort or re-ice it; QA decides. | 40 |
| `RL-02!A24` | Hours since death: copy them from the vessel's record for the trip. No record, no unloading: call QA at once. | 31 |
| `RL-02!A25` | QA reviews and signs this log within 1 week of the day it is made; the plant keeps it with the lot's records for 2 years. | 28 |
| `Instructions!A1` | How to fill in form RL-02 | 8 |
| `Instructions!A2` | 1. One line per raw-material lot, with its lot code. Start a new line for each vessel delivery, even on the same day. | 34 |
| `Instructions!A3` | 2. Hours since death: from the vessel's record, in whole hours, from the first haul of the trip to the start of unloading. | 35 |
| `Instructions!A4` | 3. Fish measured: the number of fish whose core temperature you took, the largest first; never fewer than 12. | 29 |
| `Instructions!A5` | 4. Highest core °C: the warmest reading in the lot, to one decimal, with the minus sign for frozen fish; never an average. | 39 |
| `Instructions!A6` | 5. Ice OK: write Y only if every fish you saw was completely surrounded by ice; otherwise write N. | 30 |
| `Instructions!A7` | 6. Decision code: receivers may write HLD only; QA writes ACC or REJ, signs and dates it. | 30 |
| `Instructions!A8` | 7. Never overwrite an entry: strike it through once so it stays readable, write the new value beside it and initial it. | 31 |
| `Instructions!A9` | 8. Hand the signed sheet to QA at the end of each shift; QA files it with the lot's records for 2 years. | 31 |

## 4. Briefing deck (`supplier-briefing.zh-CN.pptx`)

4.1 The same slides in the same order, each with the same named boxes (Title, Body, Callout) and its presenter notes. A Body box keeps as many lines as the English box; its limit counts all its lines together. Presenter notes have no limit.

4.2 Limits (a dash means the slide has no such box):

| Slide | Title | Body | Callout | Body lines |
|---|---|---|---|---|
| 1 | 15 | 32 | — | 1 |
| 2 | 15 | 92 | 18 | 3 |
| 3 | 15 | 97 | — | 3 |
| 4 | 15 | 77 | 21 | 3 |
| 5 | 15 | 81 | — | 3 |
| 6 | 15 | 86 | 8 | 3 |
| 7 | 15 | 73 | — | 3 |
| 8 | 15 | 91 | 12 | 3 |
| 9 | 15 | 64 | — | 3 |
| 10 | 15 | 71 | 12 | 3 |
| 11 | 15 | 89 | — | 3 |
| 12 | 15 | 74 | — | 3 |
