# UI width specification: zh-CN

**From:** Ostlake design systems, with the localisation team, Shanghai Yanting Data Services Co., Ltd.
**Applies to:** `ui-strings.zh-CN.json`, `notifications.zh-CN.json` and `support-training.zh-CN.pptx`.

## 1. Counting rule

Widths are in display columns, as the console's layout engine measures zh-CN text.

- **1 column:** each ASCII character from U+0020 to U+007E (Latin letters, digits, ASCII punctuation and the space), and the narrow spaces U+00A0, U+2002, U+2009, U+200A and U+202F.
- **2 columns:** every other character: Chinese characters, full-width punctuation, 「」“”‘’, …, —, the ideographic space U+3000 and the like.
- **0 columns:** U+200B (zero-width space) and U+FEFF.
- A placeholder (`{name}`) counts 10 columns, whatever its name. In a plural branch, `#` counts 4 columns.
- Inline tags (`<b>`, `</b>`, `<link>`, `</link>`) count 0; the text between them counts as usual.
- In a plural or select message, every combination of branches is measured with the text around it. The widest must fit.
- A unit at its limit fits. One column over does not.

*Example:* `<b>{n}</b> 项已同步。` is 21 columns: the placeholder 10, the space 1, four Chinese characters 8 and the full stop 2.

## 2. Console strings

A string's limit is the `maxWidth` in its metadata where one is given. Otherwise it is its component's limit. The component is the second segment of the key: `<feature>.<component>.<name>`.

| Component | Limit (columns) |
|---|---|
| `button` | 12 |
| `menu` | 16 |
| `tab` | 12 |
| `badge` | 10 |
| `status` | 20 |
| `label` | 40 |
| `title` | 28 |
| `empty` | 24 |
| `hint` | 32 |
| `toast` | 56 |
| `tooltip` | 80 |
| `banner` | 96 |
| `error` | 72 |
| `row`, `body`, `help` | no limit (the text wraps) |

**ICU messages.** zh-CN has one plural category, `other`. Keep `other`; you may drop `one`, `two`, `few` and `many`. Keep every explicit value branch (`=0`, `=1` and so on), because it matches its exact value in every language, and keep every select key. Keep every placeholder and tag, and keep the syntax valid.

## 3. Notifications

| Channel | Field | Limit (columns) |
|---|---|---|
| email | `subject` | 40 |
| email | `preheader` | 64 |
| email | `body` paragraphs | no limit |
| push | `title` | 20 |
| push | `body` | 72 |
| banner | `text` | 88 |

## 4. Training deck

| Shape | Limit (columns) |
|---|---|
| slide title (shape `Title`) | 34 |
| callout box (shape `Callout`) | 52 |
| body text (shape `Body`) and presenter notes | no limit |

## 5. Why the limits are hard

The console truncates a string at its limit without an ellipsis. The mobile push service rejects a title or body over its limit, and the notice is not delivered. Mail clients clip the subject and the preheader. The deck template's title and callout boxes are a fixed size, and text over the limit runs out of the box.
