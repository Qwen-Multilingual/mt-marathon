# Portal, WeChat and SMS notices: channel rules (Ormaris Medical (Shanghai) Co., Ltd.)

Each notice in `portal-notices` is published on the customer service portal, pushed as an article of our WeChat service account and sent by SMS to the hospital contacts registered for its audience. The hospital-contact email goes out from our mail system.

## Fields and limits

| Field | Where it appears | Limit | How it is counted |
| --- | --- | --- | --- |
| title | portal headline and WeChat article title | 64 characters | every character counts 1 (Han, Latin letters, digits, spaces and punctuation) |
| digest | WeChat article summary (摘要) | 120 characters | as title |
| body | portal page and WeChat article text | none | paragraphs separated by a blank line |
| sms | SMS to registered contacts | 70 characters, one message | every character counts 1, including spaces and the signature 【奥玛瑞斯医疗】 |

The limits are those of the WeChat official account platform (article title 64 characters, summary 120 characters) and of our SMS gateway, which sends a message containing Chinese as one 70-character segment and splits anything longer into several messages that may arrive out of order. Chinese SMS must therefore fit one segment.

## Format

- Keep the JSON structure, the ids and the fields `id`, `audience` and `planned` unchanged; translate `title`, `digest`, `body` and `sms`, and the email `subject` and `body`.
- Every Chinese SMS starts with the registered signature 【奥玛瑞斯医疗】 in place of [Ormaris Medical].
- Notices that have been sent are never edited or sent again. A correction goes out as a new notice that names the notice it corrects.
