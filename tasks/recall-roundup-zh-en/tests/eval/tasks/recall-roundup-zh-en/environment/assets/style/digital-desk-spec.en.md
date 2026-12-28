# Digital desk specification: push alerts, social cards and infographics

Old City Lantern English, digital desk. Applies to `alerts-and-cards.en.json`, the English version of the Chinese desk's `alerts-and-cards.zh-CN.json`, and to the English labels of the desk's infographics (`infographic-labels.en.json` from `infographic-labels.zh-CN.json`).

**Counting rule (both parts).** Characters are counted as Python counts them (`len()` on the string): every letter, digit, space, punctuation mark and superscript counts one. The publishing tools reject anything longer.

## Part A. Push alerts and social cards

### File

- One English item for every Chinese item, in the same order, with the same `id` and `type`, and with its `sent` value (when the item went out) or its `scheduled` value (when it is booked to go out) copied unchanged. These are the scheduler's records; the handbook (section 5) says what they mean for your translation.
- Translate the text fields only: `text` (push); `title`, `body` and `source` (card). Translate the top-level `package` and `desk` labels too. Add no other fields.
- UTF-8 JSON, plain text: no Markdown, emoji, hashtags or links.

### Hard limits

A push longer than 215 characters is cut off in the lock-screen preview of the phones our readers use; the card template's title, body and source boxes hold 50, 250 and 70 characters at the type size the app renders.

| Type | Field | Limit |
|---|---|---|
| push | `text` | 215 |
| card | `title` | 50 |
| card | `body` | 250 |
| card | `source` | 70 |

### Labels

A push alert opens with its label, then a space, a vertical bar and a space: 【抽检】 → `Food tests | `, 【召回】 → `Recall | `, 【视频】 → `Video | `.

### Condense the words, not the facts

The limits are tight because English runs longer than Chinese. Shorten by cutting words, never content. In every item:

- each company keeps its role as the notice gives it (labelled producer, sampled seller, supplier) and the "labelled" qualifier wherever a producer is named;
- each result keeps its source (the regulator and which notice), its scope (one batch), the standard it failed and every value, unit and date the item gives;
- a result that a company disputes keeps "disputed" and "re-test pending" (or equivalent wording);
- regulators' and companies' actions keep their exact status (style sheet section 5).

The style sheet applies in full, including section 1: where an item differs from a notice on a fact, the notice governs. Nothing may be added beyond what the item and the notice it relies on say. The names sheet's short forms are there to save space; "the provincial market regulator" may be shortened to "Shaanxi regulator" or "provincial regulator" in alerts and cards.

## Part B. Infographics

Our results infographics are long images for the app and our social accounts. The designer sets the English labels in the same template as the Chinese, at the smallest type size that stays legible on a phone, so every text box has a fixed capacity. The layout tool cuts off text that overflows its box.

### File

- Same shape as the Chinese file: the top-level `graphic` (translated) and one entry in `labels` for each Chinese label, in the same order, with the same `id`, `kind` and `max`; translate `text`. Plain text, no line breaks.
- `max` is the capacity of that label's box in the English template, in characters counted as above. It is a hard limit.

### Content

- A label is condensed under the same rule as the items in Part A: the words, not the facts. Callouts name a product, the companies behind it in their roles, the failed item and its figures; each of these must stay attributable to the right company in the right role.
- The style sheet applies in full, including section 1 and its date forms. Nothing is added.
