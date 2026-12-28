# CRM import specification: supplier contract key terms and app reminders

**Owner:** Business Systems team, Hangzhou Qingyuan Scientific Instruments Co., Ltd.
**Version:** 2.4, 9 October 2026 (2.3 of 26 September 2026 plus sections 6 and 7)
**Applies to:** key-terms workbooks and app-reminder files supplied by principals for the contract records in our CRM

## 1. Purpose

Every supplier contract has a key-terms record in our CRM. Sales, after-sales, finance and compliance staff read it on the contract screen and in the mobile app, usually without opening the contract itself. Records are loaded from one XLSX workbook per contract through the standard import job. A workbook that fails validation is rejected as a whole and nothing is loaded.

## 2. Workbook layout

- One worksheet only, named `关键条款`.
- Row 1 is the header row; each following row is one key term. No blank rows, merged cells, comments or formulas.
- Exactly four columns, A to D. The import maps columns by their header text, so the headers must read exactly as below.

| Column | Header | CRM field | Maximum length | Content |
|---|---|---|---|---|
| A | 编号 | term_key | none | The principal's row key (for example KT-07), copied unchanged. It matches updates to existing records. |
| B | 条款 | term_label | 10 characters | Name of the key term, in Chinese. |
| C | 摘要 | term_summary | 60 characters | Summary of the term, in Chinese. |
| D | 出处 | term_source | 14 characters | Clause or schedule reference, in Chinese. |

## 3. Counting characters

The maximum lengths are hard limits. Every character counts as one, whatever its width: Chinese characters, Latin letters, digits, spaces and every punctuation mark, full-width or half-width. The import does not truncate; one cell over its limit rejects the workbook. Cells in columns B to D must not be empty and must not contain line breaks.

## 4. Content

- Keep the principal's rows and their order. Do not split, merge, add or drop rows.
- Staff act on the summary alone, so a summary must keep all the substance of the principal's text: every party, period, amount, percentage, condition, exception and limitation. When a summary is too long, shorten the wording, not the content.
- Use Arabic numerals for figures in summaries where possible; it saves space.
- References follow the Chinese contract (第20.3条, 附件六). References to several provisions of the same clause or schedule may share one 第…条, as in 第20.2、20.3条.
- Our legal department asks that key terms use the contract's agreed Chinese defined terms, so that staff see the words of the signed text.

## 5. Contact

Business Systems team, crm-support@qingyuan-instruments.example

## 6. App reminders

The CRM app sends contract reminders to staff as WeCom (企业微信) messages. Reminders are loaded from one JSON file per contract, keeping the principal's reminder ids, order and fields.

| Field | Maximum length | Content |
|---|---|---|
| `title` | 12 characters | Reminder title, in Chinese. |
| `body` | 46 characters | Reminder text, in Chinese. |

- The lock-screen preview shows the title on one line and two lines of about 23 Chinese characters of the body. We do not truncate on the server: a reminder over either limit is rejected at import, and the file with it.
- Characters are counted as in section 3. A placeholder in braces, such as `{ref}`, counts as written, braces included.
- Title and body must not be empty and must not contain line breaks.
- As in section 4, a reminder keeps all the substance of the principal's text, and the agreed defined terms are used.

## 7. Correction notices

A correction to reminders already sent goes to the same users as one WeCom text message of at most 140 characters, counted as in section 3, with no line breaks.
