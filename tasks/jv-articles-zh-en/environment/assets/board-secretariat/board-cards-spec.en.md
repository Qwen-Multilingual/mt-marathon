# Board briefing cards: English content specification

Norrvik Group Legal · Board Secretariat · specification BP-CARD-EN v2 · August 2026

The board portal shows each briefing card on one tablet screen without scrolling. Directors prepare their vote from the cards, so a card must carry the whole rule in the space available.

## 1. File and structure

- UTF-8 JSON with the same structure as the Chinese deck: the same top-level keys, the same cards in the same order and the same keys in each card.
- `id`, `version` and `updated` are system fields. Copy them unchanged.
- Translate `deck`, `note` and, in every card, `topic`, `before`, `after`, `board_point` and `basis`.
- Plain text only: no Markdown, HTML, line breaks or emoji.

## 2. Field limits

Limits are maximum lengths in Unicode code points, counting spaces and punctuation. The portal rejects a deck with any field over its limit.

| Field | Maximum |
|---|---|
| `deck` | 60 |
| `note` | 300 |
| `topic` | 35 |
| `before` | 190 |
| `after` | 400 (420 for cards shown on the portal's extended layout: BC-07) |
| `board_point` | 165 |
| `basis` | 50 |

## 3. Content

- Keep every condition, exception, threshold, time limit, amount, organ and party that the Chinese field states. When a field is too long, cut words, not rules.
- A threshold says whether its figure is included and what it is counted on, as the Chinese does.
- Keep "shall", "may" and "shall not" as distinct as the Chinese keeps them.
- Do not add rules, examples, advice or caveats that the Chinese card does not contain.

## 4. Figures and abbreviations

- Write numbers in numerals, including periods, amounts, percentages and counts: "7 days", "RMB 3.5 million", "15%". Fractions such as two-thirds and half may stay in words.
- Only these abbreviations may be used: the abbreviations in column D of the glossary's Designations sheet, Art./Arts., RMB and e.g.
- Refer to the 2008 joint venture contract as "JVC" (its column D abbreviation) or in full, never by another short form.

## 5. The basis field

Cite the same sources and article numbers as the Chinese `basis`, in the same order, with the abbreviations: for example "AoA Arts. 8, 14; CL Art. 120".
