# Client portal: localized string fields

Hallam Pryce LLP client portal, matter workspace module · Field specification for translated strings · Version 2.3 (supplier release notes, May 2026)

## Files

Translated strings are imported as one JSON file per matter and locale. The import keeps the top-level keys and every string key exactly as in the English file; `matter` is copied unchanged, `locale` is set to the target locale (`zh-CN` for Simplified Chinese) and `app` is the display name shown in the header. Placeholders in braces (`{due_date}`, `{signer_name}`) are filled by the portal and must be kept exactly as written.

## Length

The portal renders every string on a single line or in a fixed box (the matter banner in the two-line header of the web matter page, every other string in the mobile app) and measures it in display columns: a character of Unicode East Asian Width W or F (Chinese characters, full-width punctuation and full-width forms) counts 2 columns; every other character, including spaces, digits, Latin letters, half-width punctuation and the characters of a placeholder, counts 1. The import rejects a file in which any string exceeds the limit for its key prefix.

| Key prefix | Shown as | Limit (columns) |
| banner | Matter banner, two-line header of the web matter page | 160 |
| nav | Navigation tab | 12 |
| status | Task status badge | 16 |
| button | Button label | 12 |
| task.*.title | Task card title, one line | 32 |
| task.*.body | Task card text, three lines | 140 |
| doc | Document list entry | 64 |
| msg | Pop-up message | 100 |

## Line breaks

Strings must not contain line breaks; the portal wraps text itself.
