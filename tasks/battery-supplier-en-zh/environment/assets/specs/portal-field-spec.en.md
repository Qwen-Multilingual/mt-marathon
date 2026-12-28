# Supplier portal: field specification for Chinese texts

Lindvaart B.V., Supplier Portal team · Version 1.6, October 2026
Applies to the action log, to the portal notices we publish to suppliers in Chinese, to the SMS reminders our gateway sends to supplier staff, and to the WeChat Work messages to supplier management that accompany them.

## 1. How the portal reads our files

1.1 The portal imports the action log as an Excel workbook and the notices as one UTF-8 JSON file. It checks every limit on import. Text over a limit is cut off at the limit without warning, so whatever comes last in a field is what suppliers lose.

1.2 Counting rule. Every character counts as one: Chinese characters, Latin letters, digits, punctuation marks (full-width or half-width) and spaces. A placeholder counts as written, braces included, so `{ship_ref}` counts as 10. Line breaks are not allowed in any field.

1.3 Example: `请于{ship_ref}前退回B-77样件。` counts 22 characters: 请于 (2), `{ship_ref}` (10), 前退回 (3), B-77 (4), 样件 (2) and 。 (1).

## 2. Action log (`action-log.zh-CN.xlsx`)

2.1 One sheet named `Actions`, with the five columns of the English log in the same order and one row per action in the same order. The header row may be in Chinese.

2.2 ID, Owner and Due are copied exactly as in the English log. Owner holds portal user IDs; Due holds ISO dates. The portal links rows to users and reminders by these three values.

2.3 Status holds exactly one of the portal's status values:

| English | Chinese |
|---|---|
| Open | 待处理 |
| In progress | 进行中 |
| Done | 已完成 |
| On hold | 暂停 |

2.4 Description: at most 55 characters. It must still say what has to be done, with every condition, exception and prohibition of the English. The ID, owner and due date are in their own columns and need not be repeated.

## 3. Portal notices (`portal-notices.zh-CN.json`)

3.1 The same JSON structure as the English file, with the same keys, the same notices in the same order, and `locale` set to `zh-CN`. The `id` and `action` values are copied exactly.

3.2 Limits: `title` at most 14 characters; `body` at most 75 characters.

3.3 Placeholders are filled in by the portal when the notice is sent. The portal recognises only `{supplier_name}`, `{contact_name}`, `{due_date}`, `{doc_id}` and `{batch_id}`. Each Chinese notice keeps exactly the placeholders of its English notice, each spelled exactly as in the English and used once; their order may change. Do not fill them in and do not add others.

3.4 A notice is the only thing a supplier's portal staff read before acting. Shorten the wording, never the content: what to do, by when, under which condition, and what not to do.

## 4. WeChat Work messages (`gm-messages.zh-CN.json`)

4.1 The same JSON structure and keys as the English file, with the messages in the same order. `id`, `channel`, `sender`, `recipient`, `status` and the time fields are copied exactly; `text` is translated.

4.2 `text`: one paragraph of at most 100 characters under the counting rule in 1.2, so that it shows in full in the WeChat Work notification preview on the recipient's phone. A general manager reads the preview, not the message, so the 100 characters must still carry every date, figure, condition and negation of the English.

## 5. SMS reminders (`sms-reminders.zh-CN.json`)

5.1 The same JSON structure and keys as the English file, with the reminders in the same order. `id`, `action`, `to`, `send_on` and `status` are copied exactly; `text` is translated.

5.2 `text`: at most 70 characters under the counting rule in 1.2, including the registered signature. A Chinese SMS is sent as one UCS-2 segment of 70 characters; our gateway sends single segments only and rejects a longer text without sending it.

5.3 Every Chinese SMS begins with our registered signature 【Lindvaart】 (11 characters), exactly as written here; the operators block messages whose signature differs.

5.4 The reminder goes to the portal user in `to`. Like a notice, it is often the only thing that person reads before acting: shorten the wording, never the content.
