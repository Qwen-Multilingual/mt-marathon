# Formats specification: text alerts, app pushes, WeChat posts and the flood card

**From:** the digital desk and the print desk, The Alderford Courier
**Applies to:** the Chinese versions of `edition/digital/` and of `edition/print/flood-card.en.docx`

## Counting rule

Every limit below is a number of characters, counted on the Chinese text exactly as delivered. Every character counts one: each Chinese character, each punctuation mark of either width, each digit, each Latin letter, each symbol, each space and each character of a link. A limited field holds no line break. A unit at its limit fits; one character over does not.

*Example:* `渡轮K3停航，详见xy.example/a` is 21 characters.

## Text alerts

Our Chinese text service sends our news alerts in Chinese and, until the Authority sends its own warnings in Chinese, relays the Authority's flood messages for riverside Alderford. The relayed messages in the series become our standing relay texts for their levels; our own alerts go to Chinese subscribers as a catch-up series in the week before the forum.

- **Limit.** At most 70 characters per alert. Chinese text is sent as UCS-2, so one message holds 70 characters; longer texts are split by the carriers and arrive out of order or not at all on many handsets, and the gateway rejects them.
- **One for one.** One Chinese alert for each English alert, with the same `id`, in the same order. Do not merge, split, drop or add alerts.
- **Links and numbers.** Keep each alert's link or phone number exactly as in the English. Links are tracked per alert: do not shorten, lengthen or swap them.
- **Call to action.** Keep it: read, sign up, comment, come, call.
- **File.** UTF-8 JSON: one object with an `alerts` array, one item per alert, each with exactly two fields, `id` (as in the English file) and `text` (the Chinese alert, on one line). The gateway rejects a file with any other field.

```json
{"alerts": [{"id": "A01", "text": "…"}, {"id": "A02", "text": "…"}]}
```

The `sent` field of the English file is the time the English alert went out. Chinese sends are recorded in the send log; the handbook (section 5) says how an alert already sent in Chinese is carried.

## App pushes

The Courier app shows a push on the lock screen as one title line and two body lines, and cuts whatever runs over.

- **Limits.** `title` at most 14 characters; `body` at most 40 characters.
- **One for one.** One Chinese push for each English push, with the same `id`, in the same order.
- **No links.** A push opens its story when tapped; it carries no link.
- **File.** UTF-8 JSON: one object with a `pushes` array, one item per push, each with exactly three fields, `id`, `title` and `body`. The app rejects a file with any other field.

## WeChat posts

WeChat shows the title and the digest (摘要) on the share card and in the subscription feed, and cuts whatever runs over its limits.

- **Limits.** Title at most 64 characters; digest at most 120 characters. Condense them as you would an alert: words go, facts stay.
- **Layout.** Markdown, laid out like the English draft: the title on the first line after `# `; the digest as a single quoted line after `> `; then the body, with the draft's `##` section headings in the same order and its bulleted lists as lists, one item per line.
- **Links.** WeChat does not allow links to outside sites in the body. Write every web address as plain text, as it appears in the draft (acour.uk/…), never as a Markdown link.

## The flood card

The card is printed with the warnings explainer as a cut-out panel for the fridge door. The panel is a single narrow column: each cell sets 12 characters to a line and holds two lines.

- **Limit.** At most 24 characters in every table cell, the header row included.
- **Layout.** A Word file with the English card's heading line, its table with the same rows and columns in the same order, and its footer line. The heading line and the footer line have no limit.
- **Levels.** The first column names each level by its sheet name.

*Credits: the relayed flood messages and our sign-up, safety and forum copy draw on public-sector wording. Contains public sector information licensed under the Open Government Licence v3.0.*
