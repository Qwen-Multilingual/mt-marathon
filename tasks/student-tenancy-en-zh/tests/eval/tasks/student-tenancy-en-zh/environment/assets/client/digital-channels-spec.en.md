# Digital channels specification

Kelderby Lettings Ltd · Digital team · Version 3.0, October 2026
Applies to the Chinese subtitles of our tenant videos, the WeChat key-facts cards and WeChat reminders we send to tenant groups, and our SMS. Read it with the Chinese style sheet. Each limit below is a hard limit of the platform that shows the text.

## 1. Counting rule for subtitles and the card

1.1 Lengths in sections 2 and 3 are counted in characters, as follows:

- a half-width character counts as 0.5: Latin letters, digits, and half-width punctuation and symbols on a standard English keyboard, plus the £ sign;
- spaces of any kind are not counted;
- every other character, including Chinese characters and full-width punctuation (，。：；！？、“”（）《》 and the like), counts as 1;
- a placeholder in braces counts as written, braces included, under the same rule.

1.2 Totals are compared with the limit as they stand, without rounding.

1.3 Example. `请于3月2日前把LX-7钥匙交回。` counts 14: 请于 (2), 3 (0.5), 月 (1), 2 (0.5), 日前把 (3), LX-7 (2), 钥匙交回 (4) and 。 (1). Written with spaces, `请于 3月2日 前把 LX-7 钥匙交回。` also counts 14.

## 2. Subtitles (`.srt`)

2.1 The video is edited and locked. The Chinese file has exactly the same cues as the English file: the same number of cues, the same cue numbers and the same start and end times, to the millisecond. Do not merge, split, add or drop cues.

2.2 Our player is a phone in portrait. It shows one line of subtitle at a time:

- each cue has exactly one line of text;
- a line has at most 15 characters under the counting rule.

2.3 Reading speed. A cue may hold at most 5 characters for each second it is on screen: a cue shown for 2.6 seconds holds at most 13 characters (2.6 × 5). The time on screen is the end time minus the start time.

2.4 Condense the words, not the content. Each cue says what Megan says in that cue. Where Chinese word order needs it, part of a sentence may move to the next or the previous cue of the same sentence, but nothing may be left out: every fact, figure, condition, exception, limitation, hedge and actor (who does what) must survive somewhere in the same sentence.

2.5 Subtitles carry no brackets of any kind (round, square or curly, half-width or full-width), no translator's notes and no on-screen labels.

## 3. WeChat key-facts card (`.json`)

3.1 The card is rendered by our WeChat template from the JSON file. The Chinese file has the same structure as the English file: the same keys at every level, the fields in the same order, `card_id` and every `key` value copied exactly, and `locale` set to `zh-CN`. Everything else that is text for the tenants is translated.

3.2 Placeholders in braces are filled in by the template when the card is sent. Each one is copied exactly, once, in the same field; its position in the sentence may change.

3.3 Limits, under the counting rule of section 1:

| Field | Limit |
|---|---|
| `title` | 16 |
| `greeting` | 40 |
| each `label` | 4 |
| each `text` | 42, except the `text` of `repairs`, 56 |
| `footer` | 30 |

3.4 A field that runs over its limit is cut off at the limit on the phone, without warning. The card is all most tenants read before acting, so each text must keep every figure, date, condition, exception and obligation of its English field, and who must act. Shorten the wording, not the content.

3.5 Telephone numbers, email addresses and our agreement reference are copied exactly.

## 4. WeChat reminders (`wechat-reminders.*.json`)

4.1 Reminders are sent through our WeChat service account as subscription messages on template `KL-TENANCY-01`. The file is sent to the WeChat API as it stands. The Chinese file keeps the structure of the English file: the same keys, `template_id` and every `id` copied exactly, the reminders in the same order, and `locale` set to `zh-CN`.

4.2 Counting rule. WeChat counts every character as one: each Chinese character, Latin letter, digit, space and punctuation mark of either width counts 1. Section 1 does not apply to reminders. Example: `B3 门禁已开通` counts 8.

4.3 Field rules. The API rejects the whole message (error 47003) if any value breaks the rule of its field:

| Field | Shows as | Type | Rule |
|---|---|---|---|
| `thing1` | 事项 | thing | at most 20 characters |
| `time2` | 时间 | time | the API's time format |
| `thing3` | 说明 | thing | at most 20 characters |
| `phrase4` | 状态 | phrase | at most 5 characters, Chinese characters only: no digits, letters, spaces or punctuation |

4.4 Each reminder is a whole message on its own: tenants read it on the lock screen and act on it without opening anything else. Keep every figure, date, condition, hedge and actor (who does what) of its English. Shorten the wording, not the content.

## 5. SMS

5.1 Our SMS gateway sends Chinese messages as single UCS-2 segments: at most 70 characters per SMS, every character counting one (Chinese characters, Latin letters, digits, spaces and punctuation of either width), our signature included. The gateway rejects a longer message; it never splits one.

5.2 Every SMS begins with our registered signature 【Kelderby】, which counts 10.
