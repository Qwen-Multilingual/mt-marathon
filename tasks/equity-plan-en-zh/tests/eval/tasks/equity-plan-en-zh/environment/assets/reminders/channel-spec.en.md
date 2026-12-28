# Equity reminders: channel specification (China)

Global Equity Plans team with Tamsett Shanghai HR Systems · Version 2.1, October 2026

Applies to `reminders.en.json` and its Chinese version. Each item goes out on one channel: the Tamsett Equity Plans app in WeCom (`wecom`) or email from equityplans@tamsett.example (`email`).

## 1. File

1.1 Return the file as UTF-8 JSON with the same structure, the same items in the same order and the same keys. Copy `id`, `channel`, `status`, `send_at`, `sent_at`, `corrects` and the `en` block exactly. Fill the `zh-CN` block with the same fields as the `en` block, in the same order, and nothing else.

1.2 Items with status `sent` have gone out; their `zh-CN` block is the Chinese employees received. Leave it exactly as it is.

1.3 The `en` block is our drafting text; only the `zh-CN` block is sent to employees in China. The limits below apply to the Chinese.

## 2. WeCom cards

2.1 WeCom items are sent as template cards of the text-notice type (`text_notice`) through the WeCom application message interface. The fields are those of the card: `main_title.title`, `main_title.desc`, `emphasis_content.title` (the large figure or date on the card), `emphasis_content.desc`, `sub_title_text`, and the `keyname` / `value` pairs of `horizontal_content_list` and the `title` of each `jump_list` entry.

2.2 Limits. WeCom's interface documentation recommends a maximum length for each field; longer text is cut off on phones, and the end of the text is lost. We treat those recommendations as hard limits:

| Field | Maximum (characters) |
| --- | --- |
| `main_title.title` | 36 |
| `main_title.desc` | 44 |
| `emphasis_content.title` | 14 |
| `emphasis_content.desc` | 22 |
| `sub_title_text` | 160 |
| `horizontal_content_list` `keyname` | 5 |
| `horizontal_content_list` `value` | 30 |
| `jump_list` `title` | 18 |

2.3 Counting: every character counts 1, including Chinese characters, letters, digits, spaces and punctuation of any width.

## 3. Email

3.1 Fields: `subject`, `preheader` (the preview text shown under the subject in the inbox list) and `body`.

3.2 Most of our employees in China read email on their phones. The iPhone Mail inbox list shows a subject on one line of about 20 Chinese characters and the preview text on two lines under it; beyond that, text is cut off. Limits: `subject` at most 40 columns; `preheader` at most 80 columns. `body` has no limit.

3.3 Counting (columns): a Chinese character, full-width punctuation mark or any other character outside basic ASCII counts 2; a basic ASCII character (Latin letter, digit, space, half-width punctuation) counts 1.

## 4. What a reminder carries

A reminder is often the only thing an employee reads before acting. Within the limits, the Chinese carries the same facts as the English: the date and time with its time zone, what the employee must do, who acts, and the consequence of missing the deadline.
