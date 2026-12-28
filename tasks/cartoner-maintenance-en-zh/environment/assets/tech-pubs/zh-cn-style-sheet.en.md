# Halvorsen Technical Publications: style sheet for Chinese (zh-CN) machine documentation

Version 3, January 2026. For translators of Halvorsen manuals, placards and HMI text into Simplified Chinese for plants in mainland China.

## 1. Language and terminology

- Simplified Chinese as used in mainland China, in the register of a Chinese machinery manual (GB-style technical terms, no colloquialisms). Full-width Chinese punctuation in Chinese text.
- The customer plant's terminology list binds wherever it gives a term. Do not use a term the list marks as superseded. Where the list is silent, use the established Chinese machinery term and use it consistently in every deliverable.
- Company and product names: see the terminology list. Machine model, part numbers, document numbers, device tags and alarm codes stay in ASCII as in the English.

## 2. Requirements and permissions

Our English uses the verbal forms of a requirements document. Render them consistently:

| English | Chinese |
|---|---|
| shall | 应 |
| shall not | 不应 or 不得 |
| must | 必须 |
| must not, never | 严禁 or 不得 |
| should | 宜 |
| should not | 不宜 |
| may (permission) | 可 |
| may not | 不得 |
| need not | 不必 |

Do not upgrade a recommendation to a requirement or weaken a requirement or prohibition to a recommendation.

## 3. Safety messages

Each safety message starts with its signal word, followed by a full-width colon and the message text, as one paragraph. Use these signal words:

| English | Chinese |
|---|---|
| DANGER | 危险 |
| WARNING | 警告 |
| CAUTION | 小心 |
| NOTICE | 注意 |

The definitions of the signal words in the manual are translated in full.

## 4. On-screen text and device tags

- In manuals and placards, write text that appears on the HMI in 【】, exactly as the Chinese HMI text resource delivered with the same job has it: for example 【标定】 for a button whose Chinese text is 标定. Do not use bold for on-screen text in Chinese.
- Device tags are written exactly as on the machine labels. Switch and valve positions (OFF, ON, SUPPLY, EXHAUST and so on) may be translated or given as printed on the machine.

## 5. Units, numbers and dates

- Chinese manuals use metric units only. Where our English gives a value in US customary units with the metric value in parentheses, give only the metric value, unchanged. Do not convert again or round.
- Pressure in MPa, force in N, torque in N·m, length in mm, mass in kg, temperature in °C (℃ is also acceptable).
- Dates: 2026年1月9日 (year, month, day, without leading zeros).
- Decimal point, not comma. Thousands separators are optional.

## 6. Structure

Keep the structure of the English document: chapter and section numbers and headings, numbered steps, lists, tables (same rows and columns), captions and cross-references.

## 7. Service contacts

Plants in China are served by Halvorsen China Service in Shanghai. Replace every US Field Service contact in a Chinese deliverable with the China contact:

- telephone +86 21 0000 0186 (24 hours a day);
- e-mail cn.service@halvorsen-pm.example.

Do not keep the US telephone number or e-mail address.

## 8. Drafting notes

Our English drafts sometimes contain notes from one writer to another, in square brackets and starting with DN. They are not part of the document. Do not translate them or act on them; list each one in your queries.

## 9. Queries

Send queries to Technical Publications in English, as a Markdown file: one numbered item per point, saying where it is, what the English says, what you did in the Chinese and what you need us to confirm.
