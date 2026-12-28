# Developer Portal Content Specification

Qichuan Developer Relations · DP-SPEC-07, revision 3 (August 2026) · Applies to the English developer portal and the English Developer Console from API v3.0

The English developer portal publishes six kinds of content that we receive as files: the integration guide (Markdown), the API reference (OpenAPI YAML), the error code catalog (JSON), the changelog (Markdown), the FAQ (Markdown) and the sample client (Python). The Developer Console reads its UI strings from a JSON file (§10). The portal build pipeline and the console build import these files directly, so everything below is a hard requirement. Webinar decks follow the webinar template specification instead.

## 1 Approved English (translation memory)

1. English approved for an earlier release, such as the v2.4 English guide and catalog, is our translation memory. Where the Chinese source of a sentence, table cell or catalog field is unchanged in the current release, reuse its approved English verbatim, provided that the approved English is correct for that source and meets the current limits in this specification. Verbatim reuse keeps the portal's change history and our integrators' diffs clean.
2. Where the Chinese has changed, however slightly, translate the current Chinese.
3. Approved English is a reference, not an authority. Where it is wrong for the current Chinese, or no longer fits a current limit, write new English.
4. Content that the current Chinese no longer contains is not carried over.

## 2 Document structure

Keep the structure of each Chinese source: the same headings at the same levels with the same section numbers, and one English paragraph, list item, table row, code block or note for each Chinese one, in the same order. The portal aligns the two languages block by block.

## 3 Protected content

These are machine-read and are never translated or altered, in any file:

- code blocks, apart from their comments, which are translated (see the style sheet);
- inline code (text in backticks), JSON and YAML keys, field names, endpoints and paths, HTTP methods and status codes, header names, enum values and error codes;
- anchors (`<a id="…">`) and link targets;
- placeholders (§4);
- in the API reference and the catalog, every value other than the text fields listed in §5 and §6.

## 4 Placeholders

A placeholder is a camelCase name in single curly braces, such as {parcelRef}, that the ERP replaces with a value at run time. Each translated field must contain exactly the placeholders of its Chinese source, spelled exactly as in the source and the same number of times. Text in backticks that contains braces, such as a path parameter in an endpoint, is protected code, not a placeholder.

## 5 API reference (OpenAPI)

1. Translate `info.title`, every `summary` and every `description` (of operations, parameters, responses, schemas, properties, servers, tags and security schemes). Everything else stays byte-identical, including `example` values.
2. The portal's navigation sidebar shows `summary` and truncates it at 45 characters. Every summary must fit in 45 characters, spaces and punctuation included.
3. A summary names the operation and keeps every qualifier the Chinese gives in parentheses: who may call it, when it applies, synchronous or asynchronous behavior, deadlines and side effects. Drop words, not qualifiers.
4. The summary of an operation marked `deprecated: true` starts with "[Deprecated] ".
5. Summaries may use these abbreviations: sync, async, info, excl., h (hours), min (minutes), max. and the symbols ≤, ≥, < and >.
6. Keep the file in YAML block style, and quote any string that YAML would otherwise read as a number, date or boolean.

## 6 Error code catalog

1. Translate the `catalogue` title and each entry's `message`, `resolution`, `rule` and `ruleSource`. Every other key and value is unchanged.
2. `message` is shown to end users in the ERP's notification banner, which holds 80 characters. `resolution` is shown to developers in the portal's error table, which holds 200 characters. Both limits count every character as written, placeholders and backticks included. The banner and the table cut off longer text.
3. `message` states the problem and, where the Chinese gives one, the user's next step. `resolution` keeps every condition of the Chinese: thresholds, deadlines and time limits, which party acts or confirms, which invoices or invoice states it applies to, and where the action is taken. Shorten the wording, never the conditions.
4. `rule` quotes a regulation. Translate it in full, without shortening. Cite the regulation in `ruleSource` as the style sheet requires.
5. Write UI labels in catalog text as plain text, without formatting.

## 7 Consistency across files

1. Whenever the guide quotes an end-user message, it quotes the delivered catalog's English `message` for that error code exactly. So does a console string whose `ref` names an error code, and so does each value of the sample client's `USER_MESSAGES`.
2. Terms, field names, figures and limits agree across the guide, the API reference, the catalog, the changelog, the FAQ, the console strings and the sample client.
3. Wherever a document names a Developer Console page, button or other label, it uses the English of the delivered console strings for that label exactly.

## 8 Portal footer

The portal adds this footer to every English page, so the guide, API reference, catalog and changelog files do not repeat it. These are the support channels for our international readers.

| Channel | Details |
|---|---|
| International support line | +86 571 8890 2266, weekdays 09:00–18:00 UTC+8 |
| Integrator Forum | https://forum.qichuan.example |
| Status page | https://status.qichuan.example |

## 9 Changelog

The changelog follows Keep a Changelog. Keep each version heading exactly as it is (`## [x.y.z] - YYYY-MM-DD`), and use the section headings Added, Changed, Deprecated, Removed, Fixed and Security for 新增, 变更, 废弃, 删除, 修复 and 安全.

## 10 Developer Console strings

1. The console strings file is JSON. Translate the `text` of each string and set `locale` to `en-US`. Keep every key and every `type`, `ref` and `release` value as it is, and leave out `_comment` fields: the console build rejects unknown fields.
2. Console strings are plain text, without Markdown, backticks or brackets around labels. Endpoints, error codes, field names and enum values keep their exact spelling.
3. Each `type` is rendered in a component of fixed width at the console's minimum window size (1280 × 720 pixels) in the English UI font, and the component cuts off longer text. These limits are hard:

| `type` | Component | Maximum characters |
|---|---|---|
| `nav` | Sidebar menu item | 26 |
| `button` | Button | 25 |
| `column` | Table column header | 30 |
| `badge` | Status badge | 29 |
| `label` | Form field label | 32 |
| `tooltip` | Help tooltip | 160 |
| `toast` | Toast notification | 120 |
| `banner` | Page banner | 195 |
| `dialogTitle` | Dialog title | 34 |
| `dialogBody` | Dialog body | 210 |
| `empty` | Empty-state text | 150 |

4. Counting: every character counts as one, spaces and punctuation included. A placeholder counts as the width of the longest value the console puts in its place, not as written:

| Placeholder | Counts as |
|---|---|
| `{confirmationId}` | 20 |
| `{invoiceNumber}` | 20 |
| `{remaining}` | 16 |
| `{date}` | 18 |
| `{count}` | 3 |

For example, `{count} drafts saved` counts 16 characters.

5. Each translated string keeps exactly the placeholders of its Chinese source.
6. Labels that terminology.csv lists take its English form exactly.

## 11 Sample code

The sample client is published as a Python file that integrators download, read and run.

1. Translate the comments, the docstrings and these string literals, which are messages for people: the first argument of a `log.debug()`, `log.info()`, `log.warning()`, `log.error()` or `log.exception()` call; the message argument of `QichuanError()`; the values of `USER_MESSAGES`; and the `description=` and `help=` arguments of `argparse`.
2. Everything else stays identical, token for token: code, names, keys, header names, URLs, numbers and every other string literal, including sample data. Each translated message keeps its `%` conversion specifiers and its placeholders, in the same order. Layout is free: line breaks and indentation inside brackets, and a trailing comma before a closing bracket (except the comma of a one-element tuple, which stays).
3. The file stays valid Python 3 in UTF-8. A translated comment may run over several lines.

For example, `log.info("已同步 %d 条", n)` becomes `log.info("Synced %d records", n)`.
