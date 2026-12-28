# OTA flagship store: listing field specification

Yuanling International Travel Service (Shanghai) Co., Ltd., for the Summit Trail Journeys flagship store
Version 2026-02. Applies to every Summit product listed in the store.

## 1. How the platform reads a listing

1.1 We upload listings as one UTF-8 JSON file. The platform checks every field automatically when we upload it. A field over its limit is cut off without warning at the limit. A field that fails the word filter (section 4) or the contact rule (section 5) takes the whole listing offline until it is fixed.

1.2 Counting: every character counts as one: Chinese characters, letters, digits, punctuation marks (full-width or half-width) and spaces.

## 2. File shape

```json
{
  "store": "峰径旅行官方旗舰店",
  "products": [
    {
      "code": "XXX0",
      "title": "...",
      "selling_points": ["...", "...", "...", "..."],
      "booking_notice": "...",
      "inclusions": "...",
      "exclusions": "..."
    }
  ]
}
```

One object per product, in the order of the US listing copy, with exactly these keys. The product code is our system key and must be copied exactly. Every text field is one line of plain text: no line breaks, no HTML, no Markdown.

## 3. Fields

| Field | Limit (characters) | Must carry |
|---|---|---|
| title | 30 | the Chinese journey name, the number of days, the park, the start city and the small-group maximum |
| selling_points | exactly 4 items, 20 each | one concrete fact per item, kept in the order of the US copy |
| booking_notice | 180 | everything a customer must know or do before travel: deposit and balance, minimum group and what happens if it is not reached, the insurance requirement and its minimum cover, and any park rule the customer must act on or follow |
| inclusions | 120 | every included item, with the condition that limits it (which days, which meals, which arrival times) |
| exclusions | 100 | every excluded item, with its condition |

An inclusion stated without its condition is a promise we cannot keep, and the platform holds us to the listing.

## 4. Word filter

4.1 The platform's filter does not read context. It rejects a field containing any of these, in any sense and in any position: 最, 第一, 首个, 唯一, 顶级, 极致, 国家级, 世界级, 首选, 独家, 绝对, 100%.

4.2 So 第1天 passes and 第一天 does not; 最晚 and 最低 fail too. Write 首日, 不晚于, 至少 and the like instead.

## 5. Contact rule

No contact details or addresses of any kind in any field: no phone numbers, no websites or domain names (including official ones), no email addresses, no WeChat or QQ IDs. The platform treats them as routing customers off the platform. Where a customer has to book or file something themselves, say what and where in words (for example 美国政府的EVUS登记网站 for the visa update).

## 6. Prices

Tour prices and supplements are shown by the platform's price module from our rate upload. Do not state the tour price or a supplement amount in any text field; a supplement may be named without its amount. Other fees a customer pays themselves may be stated in US dollars.
