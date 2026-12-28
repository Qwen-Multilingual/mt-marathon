# Manager Hub quick-answer cards: English content specification

Brennwald Drive Systems (Suzhou) Co., Ltd. · HR Systems · specification MH-CARD-EN v2 · January 2026

The Manager Hub app shows each card on one phone screen without scrolling. Expatriate line managers act on a card without opening the contract or the handbook. The English deck must therefore fit the app's fields and still carry the whole rule.

## 1. File and structure

- Deliver UTF-8 JSON with the same structure as the Chinese deck: the same top-level keys, the same cards in the same order, and the same keys in each card.
- `id`, `version` and `updated` are system fields. Copy them unchanged.
- Translate `deck`, `note` and, in every card, `topic`, `question`, `answer` and `basis`.
- Plain text only: no Markdown, HTML, line breaks or emoji.

## 2. Field limits

Limits are maximum lengths in Unicode code points, counting spaces and punctuation. The app truncates anything longer, and truncated cards are rejected at import.

| Field | Maximum |
|---|---|
| `deck` | 60 |
| `note` | 300 |
| `topic` | 40 |
| `question` | 100 |
| `answer` | 380 |
| `basis` | 60 |

## 3. Content of the answer

- Keep every condition, exception, threshold, time limit, amount, rate and party that the Chinese answer states. When the text is too long, cut words, not rules.
- A threshold must say whether its figure is included, as the Chinese does. The deck's `note` states the convention the Chinese cards use.
- Keep "may", "must" and "may not" as distinct as the Chinese keeps them.
- Do not add rules, examples, advice or caveats that the Chinese card does not contain.

## 4. Figures and abbreviations

- Write numbers in numerals, including periods, amounts and percentages: "7 weeks", not "seven weeks"; "11 years", not "eleven years"; 65%; RMB 7,250. Multipliers and fractions such as "twice" and "half" may stay in words.
- Only these abbreviations may be used in cards: the card abbreviations in the Designations sheet of labour-glossary.xlsx, together with Art./Arts. (Article/Articles), max., min., e.g., HR and RMB.

## 5. The basis field

- Cite the same sources and article numbers as the Chinese `basis`, in the same order, with the card abbreviations: for example "LCL Art. 51; HB Arts. 8, 11".
- Write article numbers in numerals.
