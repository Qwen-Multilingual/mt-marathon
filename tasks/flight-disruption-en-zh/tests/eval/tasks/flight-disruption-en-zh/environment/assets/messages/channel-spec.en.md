# SMS and app push: specification for Chinese messages

Fenmoor Airways · Customer Communications and Digital · Version 2.4, September 2026
Applies to the message export (`sms-push-export.en.json`) and to correction files.

## 1. The export

1.1 The export lists every message of a disruption event with its ID, channel, status, audience, send time and English fields. Return it as UTF-8 JSON with the same structure, the same items in the same order and the same keys. Copy `id`, `channel`, `status`, `audience`, `send_at`, `sent_at` and the `en` block exactly.

1.2 Fill the `zh-CN` block of every item whose status is `scheduled` or `draft`, with the fields of its channel (sections 2 and 3) and nothing else.

1.3 Items with status `sent` already carry the Chinese that went out. Leave their `zh-CN` block exactly as it is.

1.4 Placeholders in braces (`{booking_ref}`) are filled in by the sending system. Keep each placeholder of the English field in the Chinese field, spelled exactly, once. A placeholder counts towards the limits as written, braces included.

## 2. SMS

2.1 Field: `text`.

2.2 Our SMS go out through an international gateway under the sender ID FENMOOR. A message containing Chinese characters is sent in UCS-2: one segment holds 70 characters, and a longer message is split into segments of 67 characters each, which the phone joins up again. Disruption SMS may use at most two segments. Limit: `text` at most 134 characters.

2.3 Counting: every character counts one, whatever it is: Chinese characters, letters, digits, spaces, and punctuation of either width.

2.4 The sender ID shows who the message is from. Start the text with our name only where the English does.

## 3. App push

3.1 Fields: `title`, `body`.

3.2 On Android phones in mainland China our app's pushes go through the phone makers' own push services. The strictest of them in each field, which we apply to every push on every platform, accepts a title of at most 40 characters and a body of at most 100 characters and rejects longer ones. Limits: `title` at most 40; `body` at most 100.

3.3 Counting: every character counts one, as for SMS (2.3).

## 4. Times and audiences

4.1 `send_at` and `sent_at` are UK time. Times inside messages are local at the departure airport unless the message says otherwise.

4.2 `audience` is for our records; it is not translated.

## 5. Corrections

5.1 When a fact in a sent message changes, we send a correction to the same audience on the same channel. It follows that channel's fields, limits and counting.

5.2 A correction file is UTF-8 JSON with an `items` list. Each item has `id` (the corrected item's ID followed by `-C`, for example `SMS-07-C`), `channel`, `corrects` (the corrected item's ID), `status` (`draft`) and a `zh-CN` block.

5.3 The SMS text and the push title of a correction begin with 更正. A correction says which flight and date it is about, what we said before, what is now the case, and what the passenger should do now.

5.4 Send one correction for each sent item whose content has changed, and none for sent items whose content still holds.
