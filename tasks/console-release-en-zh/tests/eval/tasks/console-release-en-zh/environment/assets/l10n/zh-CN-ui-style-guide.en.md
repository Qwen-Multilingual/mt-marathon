# zh-CN style guide: Ostlake Vault

**From:** the localisation team, Shanghai Yanting Data Services Co., Ltd.
**Applies to:** the console strings, the admin guide, the release notes, the notifications and the support training deck.

## 1. Register and address

- Simplified Chinese, mainland usage, plain and direct.
- Address the reader as 您 in the console strings, the admin guide, the release notes and the notifications. The training deck is for our own support staff: address them as 你 or 大家.
- When the English says *we*, it means the service, run by Ostlake and by us: write 我们.
- Keep who does what as the English says it. A role, *you*, *we* or a named person stays with its action.

## 2. Obligation and possibility

| English | Chinese |
|---|---|
| must, have to | 必须, 须 |
| must not; may not and can't, where they mean not allowed | 不得, 不能 |
| may not, where it means might not | 可能不 |
| can, may (allowed or able) | 可以, 可 |
| only | 只有, 仅 |

## 3. Punctuation and spacing

- Full-width punctuation in Chinese text (，。：；？！（）「」“”). Half-width inside Latin text, code, paths and placeholders.
- One half-width space between a Chinese character and a Latin letter, a digit or a placeholder. A date written with 年, 月 and 日 takes no spaces inside it. No space next to full-width punctuation.
- No closing punctuation on buttons, menu items, tabs, badges, labels, status texts, hints and titles, except a question mark on a title that asks a question.
- Toasts, tooltips, banners, errors, help texts and body texts end with a full stop (。).
- Write an ellipsis as … where the English UI string has one.

## 4. UI labels in running text

- When a string, the admin guide, the release notes, the notifications or the deck names a console label, write the delivered zh-CN of that label exactly, inside 「」.
- A label in bold in the English Markdown (**Label**) becomes 「…」 in the Chinese, without bold.
- A label that the release removed is cited by the zh-CN under which customers knew it.

## 5. Names, numbers and dates

- Do not translate Ostlake, Ostlake Vault, file and product names, region names, paths, keys, API names or placeholders.
- Arabic numerals. Units in Chinese: 天, 小时, 分钟.
- Dates as 年月日 without leading zeros. Times on the 24-hour clock, with the time zone as the English gives it.

## 6. Quoting a standard

- Translate a quotation from a document in `reference/` faithfully, inside “ ”, and keep the citation (document, revision, section) as the English gives it.
- Use the glossary's terms for the standard's terms, and keep the standard's own distinctions: a term of art in the standard is never replaced by a looser word.

## 7. Markdown

- Keep each heading at its level, each list as a list, each table with its rows and columns, and code and paths unchanged.
