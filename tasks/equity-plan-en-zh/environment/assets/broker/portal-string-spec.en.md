# Pellbrook Online: client string specification for translators

Pellbrook Equity Services · Participant Experience · Version 7.3, June 2026

This specification applies to every client string export (`PB-LOC-…`). It describes the file format, the width of each string type and how width is measured. Client-specific wording, terminology and style come from the client's own style guide.

## 1. File

1.1 Return the export as UTF-8 JSON with the same structure: the same strings in the same order, each with the same `key`, `type` and `en` values. Fill in `zh-CN` for every string. Change nothing else, and add no keys.

1.2 Placeholders in braces (`{date}`) are filled in by Pellbrook Online when the page is shown. Keep every placeholder of the `en` string in the `zh-CN` string, spelled exactly, once. Do not add placeholders.

1.3 Numbered workflow steps (`type` `step`) keep their number and full stop at the start: `1. `, `2. `, `3. `.

## 2. String types and widths

Every string is shown in a fixed area of the page. The width of that area does not change with the language, and Pellbrook Online does not wrap or shrink text to fit: text that is too wide is cut off at the edge of the area, without an ellipsis. Each string must fit the width of its type.

| Type | Where it is shown | Maximum width (columns) |
| --- | --- | --- |
| `nav` | Navigation bar and tabs, one line | 16 |
| `button` | Buttons, one line | 16 |
| `label` | Field labels and table column headings, one line | 24 |
| `heading` | Page and panel headings, one line | 40 |
| `step` | Workflow step bar, one line | 28 |
| `error` | Error message under a form field, two lines of 48 | 96 |
| `tooltip` | Information tooltip, two lines of 56 | 112 |
| `banner` | Message banner at the top of a page, two lines of 75 | 150 |
| `confirm` | Body of a confirmation dialog, three lines of 60 | 180 |

## 3. Measuring width

3.1 Width is measured in columns, as the page's fixed-width layout grid counts them:

- a Chinese character, a full-width punctuation mark or symbol (including `，`, `。`, `：`, `（`, `）`, `“`, `”`, `、`) or any other character outside basic ASCII takes 2 columns;
- a basic ASCII character (Latin letter, digit, space, half-width punctuation such as `.`, `,`, `:`, `%`, `-`, `/`) takes 1 column.

3.2 A placeholder counts as 12 columns, whatever its name, because Pellbrook reserves 12 columns for the longest value it may hold.

3.3 Two-line and three-line types are measured as a whole: the limit is the total width, and the line break falls where the layout puts it. Do not insert line breaks.

## 4. Testing

Our localisation QA rejects any string over its width. A rejected export goes back to the translator and delays the client's release.
