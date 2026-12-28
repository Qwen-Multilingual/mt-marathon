# Supplier portal: field specification for Chinese texts

Ostrel Bay Seafoods, Inc. · Supplier Portal team · Version 3.2, September 2026
Applies to the notices and tasks we publish to suppliers in Chinese (`portal-fields.zh-CN.json`) and to the audit tracker the portal imports (`audit-tracker.zh-CN.xlsx`).

## 1. How the portal shows Chinese text

1.1 Supplier staff read notices and tasks in the portal's mobile view and in the WeCom preview it sends. Each field has a fixed slot, sized when the English layout was set. The portal cuts any text over its limit at the limit, without warning, so whatever comes last in a field is what the supplier loses.

1.2 Counting rule. Every character counts as one: Chinese characters, Latin letters, digits, punctuation marks (full-width or half-width), symbols and spaces. A placeholder counts as written, braces included, so `{ship_date}` counts as 11. Line breaks are not allowed in any field.

1.3 Example: `请于{ship_date}前上传B-12记录。` counts 23: 请于 (2), `{ship_date}` (11), 前上传 (3), B-12 (4), 记录 (2) and 。 (1).

## 2. Notices and tasks (`portal-fields.zh-CN.json`)

2.1 The same JSON structure as the English file: the same keys, the same notices and tasks in the same order, and `locale` set to `zh-CN`. `id`, `status`, `sent_at`, `send_at` and `findings` are copied exactly.

2.2 Placeholders are filled in by the portal when it sends. It recognises only `{lot_code}`, `{raw_lot}`, `{entry_no}` and `{due_date}`. Each Chinese field keeps exactly the placeholders of its English field, spelled exactly as in the English and each used once; their order may change. Do not fill them in and do not add others.

2.3 `due`: the portal shows a due date, never a period. Where the English gives a period counted from an event, write the date on which the period ends; where it gives a date, write that date. Write dates as 2031年4月9日 (the ISO form 2031-04-09 is also read). Count periods as Schedule Q to the supply agreement (section 1.4) sets out. Any other value is translated.

2.4 A notice or task is often the only thing a supplier's staff read before acting. Shorten the wording, never the content: who does what, by when, under which condition, and what not to do.

2.5 Limits, in characters under 1.2:

| Item | `title` | `body` | `summary` | `due` |
|---|---|---|---|---|
| `N-01` | 23 | 90 | — | — |
| `N-02` | 11 | 65 | — | — |
| `N-03` | 9 | 74 | — | — |
| `N-04` | 12 | 64 | — | — |
| `N-05` | 18 | 57 | — | — |
| `N-06` | 21 | 67 | — | — |
| `N-07` | 23 | 67 | — | — |
| `N-08` | 7 | 70 | — | — |
| `T-01` | 9 | — | 57 | 11 |
| `T-02` | 14 | — | 49 | 12 |
| `T-03` | 5 | — | 43 | 12 |
| `T-04` | 6 | — | 53 | 12 |
| `T-05` | 7 | — | 52 | 12 |
| `T-06` | 8 | — | 53 | 12 |
| `T-07` | 7 | — | 42 | 11 |
| `T-08` | 7 | — | 45 | 7 |
| `T-09` | 6 | — | 46 | 12 |
| `T-10` | 5 | — | 40 | 12 |

## 3. Audit tracker import (`audit-tracker.zh-CN.xlsx`)

3.1 A sheet named `Tracker`, with every cell in the same position as in the English workbook. The import reads only that sheet; keep the workbook's other sheets as they are in the English, translated as the handbook sets out. ID, Owner and Due are copied exactly; Due holds ISO dates. The portal links each row to its task by these three values.

3.2 Grade holds exactly one of the portal's values: 严重 (critical), 主要 (major), 一般 (minor).

3.3 Required action: at most 70 characters under 1.2. Finding and Evidence have no limit.
