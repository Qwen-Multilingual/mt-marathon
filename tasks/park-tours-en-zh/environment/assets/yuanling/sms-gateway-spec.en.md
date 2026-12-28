# SMS gateway: Chinese pre-departure reminders

Yuanling International Travel Service (Shanghai) Co., Ltd., customer operations
Version 2026-02. Applies to the Chinese texts we send to booked guests' mainland mobile numbers through our SMS gateway (`sms-reminders.zh-CN.json`).

**Header notes**

- **Limit:** every reminder goes as one segment of at most 70 characters, our signature included.
- **Signature:** the gateway puts our signature 【远岭国旅】 (6 characters) in front of every message by itself, so the text you deliver may have at most 64 characters.
- **Counting:** every character counts one: Chinese characters, letters, digits, spaces and punctuation marks, full-width or half-width.
- **Why:** the carriers split a Chinese text of more than 70 characters into segments of 67. Our guests read these reminders at home and abroad; over roaming, segments often arrive separately, out of order or not at all, and we pay for every segment.

## 1. The file

`sms-reminders.zh-CN.json` keeps the English file's structure: `locale` becomes `zh-CN`; `messages` keeps the same messages in the same order, each with its `id`, `journeys` and `send` values copied unchanged and only `text` translated. The `notes` array is not carried.

## 2. The text

- One line of plain text: no line breaks, no emoji.
- No web addresses, phone numbers or email addresses: the carriers block messages that carry unregistered links or numbers. Where a guest has to book or file something online, name the site in words (for example 美国驻华使馆签证预约网站 for a visa appointment).
- Address the guest as 您.
- Each message is read on its own. Wherever a message gives a US time, it says in that message that the time is 美国山地时间 or MT; where the guest must act at that moment, Beijing time follows in brackets, as the style sheet sets out.
- Dates without the year (3月12日), unless the year is needed.
