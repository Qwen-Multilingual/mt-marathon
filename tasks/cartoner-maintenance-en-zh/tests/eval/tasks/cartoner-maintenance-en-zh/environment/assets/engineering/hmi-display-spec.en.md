# CT-450 Chinese HMI, alarm list, placard and checklist: display specification

Halvorsen Packaging Machinery, Controls Engineering. Document HPM-CT450-DS, Revision C, February 2, 2026. Applies to the Chinese (zh-CN) text of the CT-450 HMI text resource, alarm list, machine placard and preventive-maintenance checklist. Revision C adds section 6.

## 1. How text is measured

The HMI, the placard and the printed checklist are laid out in display columns. Count every character of a text as follows:

- A character whose Unicode East Asian Width property is Wide (W) or Fullwidth (F) counts **2 columns**. In practice: every Chinese character, and full-width punctuation and symbols such as ，。、：；！？（）【】 and full-width letters or digits.
- Every other character counts **1 column**: ASCII letters, digits, half-width punctuation, spaces, and symbols such as ° ± – — · < > /.
- A placeholder ({0} to {9}, %d, %s) is replaced at run time by a value up to 6 columns wide. Count each placeholder as **6 columns**, whatever its own length.

Worked example. The text `进给压力{0} kPa` counts 4 × 2 + 6 + 1 + 3 = 18 columns: four Chinese characters, one placeholder, one space and three ASCII letters.

A text that exceeds its limit is cut off on the screen. Limits are maximums, not targets.

## 2. HMI text resource (`hmi-strings.zh-CN.json`)

- Keep the structure of the English resource: the same top-level fields and the same keys in `strings`. Set `locale` to `zh-CN`. Do not rename, remove or reorder keys; add a key only where an ECN adds one.
- UTF-8, without a byte-order mark.
- The widget class is the key prefix. Column limits:

| Prefix | Widget | Limit (columns) |
|---|---|---|
| `ttl.` | Screen title | 16 |
| `btn.` | Button | 10 |
| `lbl.` | Field label or value text | 16 |
| `sts.` | Status bar | 24 |
| `msg.` | Message or confirmation dialog | 56 |
| `alm.` | Alarm banner | 20 |

- Placeholders are not translated. Each translation contains the same placeholders as its English text, each as often as in the English. `{n}` placeholders may change their order; `%d` and `%s` keep theirs.
- Where a message refers to a button, use the button's Chinese text from the same resource.

## 3. Protected tokens

Write these exactly as in the English, in ASCII characters, in every Chinese deliverable:

- device tags, for example Q1, Q7, K10, LV-01, MB-1, TP-2, PRV-7, PG-01, PS-01, S1, X40, Y4, H40, +CC1, +DC1;
- alarm codes (A101 and so on), checklist item numbers (1.1, 2.1 and so on) and document numbers (HPM-…).

Values keep their figures and SI unit symbols (V, V DC, MPa, %, s); °C may also be written ℃, and minutes may be written 分钟 or min.

## 4. Alarm list (`alarm-list.zh-CN.xlsx`)

The HMI imports the alarm list. Keep the sheet name `Alarms`, the four columns in their order (code, message, cause, remedy), the header row in row 1 and one row per alarm from row 2, in ascending code order. Add a row only where an ECN adds an alarm. The header row may be translated.

| Column | Use | Limit (columns) |
|---|---|---|
| A Code | Alarm code | protected, unchanged |
| B Message | Alarm banner; must be identical to the `alm.` text of the same code in the HMI resource | 20 |
| C Cause | Printed alarm list only | no limit |
| D Remedy | Alarm help pop-up on the HMI | 64 |

Shorten the wording, never the content. Every action, value, device tag, prohibition and condition of the English remedy (what must be done first, what is allowed only after something else, how long to wait) must still be there in the Chinese.

## 5. Machine placard (`loto-placard.zh-CN.pptx`)

The placard is printed at A3 size, laminated and mounted beside main disconnect Q1. Keep the one slide, its seven text boxes with their names, positions and sizes, and the type sizes. Do not add or remove shapes. Each paragraph is one printed line.

| Box | Content | Lines (max) | Columns per line (max) |
|---|---|---|---|
| Title | Title and machine serial number | 1 | 44 |
| Warning | Warning band | 3 | 44 |
| Sources | One line per energy source, in the English order | 6 | 48 |
| Steps | Lockout sequence; each step starts a new line with its number; a step may run over to the next line | 10 | 48 |
| Restore | Return to service | 3 | 48 |
| Rules | Rules for locks | 3 | 48 |
| Footer | Company, service contact, placard number | 1 | 72 |

The same rule applies as for the alarm list: shorten wording, never content.

## 6. Preventive-maintenance checklist (`pm-checklist.zh-CN.xlsx`)

The HMI imports the checklist for its **MAINTENANCE** screen: it tracks each item's interval, raises A504 when an item falls due, shows the item's Task text in the task panel and puts its Lockout text in place of `{1}` in `msg.maint_task`. The HMI reads only the operating hours from the Interval cell; the calendar interval is set in the import from the item number. The plant also prints the sheet for the clipboard at the machine, where operators and technicians sign each item off. Both read the same cells.

Keep the sheet name `Checklist`, the six columns in their order, the header row in row 1 and one row per item from row 2, in the English order. The header row may be translated. Item numbers (column A) and references (column E) are copied unchanged; column F stays empty for the signatures.

| Column | Use | Limit (columns) |
|---|---|---|
| A Item | Item number | protected, unchanged |
| B Interval | Interval field of the MAINTENANCE screen and the printed sheet | 16 |
| C Task | Task panel: two lines of 44 columns, beside the item list on the MAINTENANCE screen; the printed cell is the same size | 88 |
| D Lockout | Replaces `{1}` in `msg.maint_task` | 6 |
| E Ref. | Document and section the item follows | protected, unchanged |
| F Done | Signature and date, filled in at the machine | left empty |

- The panel does not scroll and the printed cell does not grow. Shorten the wording, never the content: every action, value, device tag, prohibition and condition, and who does what (operator, maintenance technician, electrician, authorized employee, line leader), must still be there in the Chinese.
- Where a task names an HMI screen, button or status text, use its Chinese text from the HMI resource delivered with the checklist.
