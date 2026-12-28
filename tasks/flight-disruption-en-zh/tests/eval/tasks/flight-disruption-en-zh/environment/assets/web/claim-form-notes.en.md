# Claim form: notes for translators

Fenmoor Airways · Digital Products · Claim form v5 (live from 1 September 2026)

The disruption claim form at fenmoor.example/claims is built from the string file `claim-form-strings.en.json`. Passengers use it to claim compensation and to send us receipts for expenses. Most Chinese-speaking passengers fill it in on a phone.

## 1. File

- Return the file as UTF-8 JSON with the same structure. Keep `key`, `type` and `en` of every string exactly; fill `zh-CN`.
- Keep the order of the strings. Do not add or remove strings.
- Placeholders in single braces (`{max_files}`, `{max_mb}`) are filled in by the form. Keep each placeholder of the English, spelled exactly, once.

## 2. Width limits

The form is laid out for a 360-pixel phone screen with a content column 328 pixels wide. Labels, headings and options are set at 16 px on one line; help texts and error messages at 14 px on at most two lines; buttons are 160 pixels wide at 16 px. Text that does not fit is cut off with an ellipsis, and the passenger loses the end of it.

We measure width in units: every Chinese character and every full-width punctuation mark counts 2, including the Chinese quotation marks “ ” ‘ ’, the ellipsis …, the dash — and the middle dot ·, which our Chinese font sets full width; every other character (Latin letters, digits, spaces, half-width punctuation) counts 1.

| `type` | What it is | Limit (width units) |
|---|---|---|
| `heading` | Step and section headings | 40 |
| `label` | Field labels | 40 |
| `option` | Choices in a list or radio group | 40 |
| `button` | Buttons | 20 |
| `help` | Help text under a field | 92 |
| `error` | Error messages | 92 |
| `text` | Paragraphs (declarations, notices) | no limit |

Apply the limit of a string's type to every string of that type.

## 3. Content

- Error messages tell the passenger what to fix. Keep the example values and formats they give.
- The declaration and the privacy notice (`type` `text`) are approved by our Legal team. Translate them in full.
