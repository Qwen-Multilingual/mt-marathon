# Seller Portal notifications: channel specification for Chinese

Wrenfield Market · Seller Messaging · Version 3.2, August 2026
Applies to `notifications.zh-CN.json` and to correction files. The export (`notifications.en.json`) lists every item with its channel, status and English fields; you fill in the `zh-CN` block of each item that has not been sent.

## 1. File

1.1 Return the export as UTF-8 JSON with the same structure, the same items in the same order and the same keys. Copy `id`, `channel`, `status`, `audience`, `send_at`, `sent_at` and the `en` block exactly. Fill `zh-CN` with the fields of the item's channel (section 2–4) and nothing else.

1.2 Placeholders in braces (`{store_name}`) are filled in by the sending system. Keep each placeholder of the English field in the Chinese field, spelled exactly, once. Do not add others.

1.3 Items with status `sent` already carry the Chinese that went out. Leave their `zh-CN` block exactly as it is.

1.4 Items with status `draft` are not scheduled yet; their `send_at` stays null until Seller Messaging schedules them.

## 2. Message center

2.1 Fields: `title`, `summary`, `body`.

2.2 The message list shows the title on one line and the summary on two lines under it. Titles longer than 26 characters and summaries longer than 80 characters are cut off with an ellipsis, so the end of the text is lost. Limits: `title` at most 26 characters; `summary` at most 80 characters. `body` has no limit.

2.3 Counting: every character counts 1 (Chinese characters, letters, digits, spaces, punctuation of any width). A placeholder counts as written, braces included.

2.4 The summary is what most sellers read. Within the limits in 2.2, it carries the same kinds of facts as the body for that change: amounts with what they are charged on, dates, who is affected and any exception. It is a digest of the body, not a copy; the body gives the full detail.

## 3. App push

3.1 Fields: `title`, `body`.

3.2 Pushes reach Android phones through the phone makers' push services. The strictest of these accepts a notification title of at most 20 Chinese characters and a body of at most 50, counting one Chinese character as two Latin characters, and rejects longer pushes for every phone on that service. We apply that limit to every push.

3.3 Counting (bytes): every character outside basic ASCII counts 2 (Chinese characters, full-width punctuation, symbols such as – or ≥); every basic ASCII character counts 1 (Latin letters, digits, spaces, half-width punctuation, $). Limits: `title` at most 40; `body` at most 100.

## 4. SMS

4.1 Field: `text`.

4.2 Chinese SMS go out through our mainland gateway as single segments. A segment of a message containing Chinese holds 70 characters, signature included; our gateway does not send longer messages and rejects them. Limit: `text` at most 70 characters.

4.3 Counting: every character counts 1, including the signature, letters, digits, spaces and punctuation of any width.

4.4 Every Chinese SMS starts with our registered signature 【Wrenfield】 exactly as written here (11 characters). The mobile operators block messages whose signature differs from the registered one.

## 5. Correction files

5.1 A correction goes out on each channel of the item it corrects and follows that channel's fields, limits and counting rules.

5.2 A correction file is UTF-8 JSON with an `items` list. Each item has `id` (the corrected item's ID followed by `-C`, for example `SMS-12-C`), `channel`, `corrects` (the corrected item's ID), `status` (`draft`) and a `zh-CN` block. Message-center and push correction titles begin with 更正. A correction says what changed, from what to what, and what the seller should now do.
