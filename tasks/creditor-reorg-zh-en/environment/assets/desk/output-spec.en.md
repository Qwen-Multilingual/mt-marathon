# Voting portal, SMS forwarding, claims tracker and committee deck: English specification

**Issued by:** Group Credit Control, Drevlan Hidravlika d.d.
**Version:** 2.0, 14 October 2026
**Applies to:** the English strings the administrator's voting platform shows to overseas creditors (JSON), the administrator's text messages that the Shanghai office's SMS gateway forwards to Group Credit Control's phones (JSON), the claims tracker loaded into the Group credit dashboard (Excel) and Credit Committee briefing decks (PowerPoint).

> **Header notes.** Every unit below is read on its own: a portal help text in a pop-up, a forwarded text message on a phone, a tracker cell as a dashboard tile, a deck box on a shared screen. A reader must understand each unit without the rest of the file. Where a unit says that someone did, must, may or will do something, the English names that party (Drevlan, the administrator, the Court, the proxy, Group Legal, the Credit Committee, the investor), or addresses the creditor as "you" where the file's own note says so. Where a unit gives a period, it states the event the period runs from. Where a unit gives an amount, it keeps the class or tranche the amount belongs to. Limits are hard: the platform rejects the whole file if one string is over its limit; the dashboard cuts a cell at its limit without warning; the deck template does not shrink text; the gateway drops anything beyond two segments.

## 1. Counting rule (portal, tracker, deck)

- Every character counts 1: letters, digits, spaces, punctuation and symbols.
- Leading and trailing spaces count. Limited texts contain no line breaks.
- A text at its limit is accepted; one character over is not.

*Example:* `Agent posts the bond by 4 June.` counts 31.

## 2. Voting portal strings (JSON)

The file keeps `platform_id`, `locale` and `strings`, in that order, and every key in `strings` in the order of the source. Set `locale` to `en-GB`. The platform rejects unknown fields. Each string has its own limit (the width of its label or pop-up):

| Key | Limit |
|---|---|
| `login.title` | 61 |
| `login.claim_no.label` | 14 |
| `login.claim_no.help` | 172 |
| `login.code.help` | 198 |
| `login.error.locked` | 118 |
| `proxy.upload.label` | 29 |
| `proxy.upload.help` | 262 |
| `proxy.error.late` | 106 |
| `proxy.status.help` | 210 |
| `vote.group.help` | 195 |
| `vote.amount.help` | 177 |
| `vote.not_eligible` | 102 |
| `vote.choice.label` | 10 |
| `vote.choice.help` | 89 |
| `vote.submit.button` | 15 |
| `vote.submit.confirm` | 76 |
| `vote.window.help` | 196 |
| `vote.threshold.help` | 135 |
| `option.label` | 48 |
| `option.help` | 219 |
| `option.cap.help` | 183 |
| `result.help` | 118 |
| `docs.help` | 185 |
| `revoke.help` | 177 |
| `objection.help` | 184 |

## 3. SMS forwarding (JSON)

The file keeps `feed_id`, `locale` and `messages`, in that order; each message keeps `id`, `received_at` and `from`; only `body` is text. Set `locale` to `en-GB`.

- The gateway forwards each `body` as at most **two concatenated segments**.
- If every character of the body is in the GSM 7-bit default alphabet, a body may hold **306** units: each character counts 1, except the GSM extension characters `^ { } \ [ ~ ] | €`, which count 2.
- Before counting, the gateway replaces typographic quotes and apostrophes with straight ones and en and em dashes with a hyphen.
- If any other character outside the GSM 7-bit alphabet remains (for example `≤`, `≥`, `≈`, `×`, `→`, Chinese characters), the whole body is sent in UCS-2 and may hold only **134** characters.
- A body over its limit is cut by the gateway; the cut-off text is lost.

## 4. Claims tracker (Excel)

### Sheet 1 (actions)

- Keep the sheet layout: the title and subtitle rows, the header row, one row per action, columns A to I.
- Column A (ID) and column I (limits) are copied as they stand.
- Columns B (action), D (period and start), F (if missed) and H (notes): the limit for each row is in its column I, written as letter and number (`B 140` means column B of that row may hold 140 characters). A cell holding only a dash has no limit.
- Column C (who acts): 32.
- Column E (due date): a date written as `7 Jun 2028 (Wed)`, or `TBC` where the date is not yet known.
- Column G (status): exactly one of `Open`, `In progress`, `Done`, `Awaiting Credit Committee`.

### Sheet 2 (treasury updates)

- Keep the layout: the header row and one row per update, columns A to F.
- Columns A (ID), C (sent) and F (limit) are copied as they stand. Column B (status): `Sent` or `Draft`.
- Column E (text): the limit for each row is in its column F.

## 5. Committee deck (PowerPoint)

Keep the slide order and the shape names. Presenter notes have no limit. The template's text boxes differ by slide:

| Slide | `Title` | `Box 1` | `Box 2` |
|---|---|---|---|
| 1 | 83 | 228 | 228 |
| 2 | 94 | 256 | 238 |
| 3 | 65 | 264 | 235 |
| 4 | 116 | 203 | 258 |
| 5 | 82 | 192 | 245 |
| 6 | 82 | 197 | 208 |
| 7 | 75 | 235 | 234 |
| 8 | 98 | 229 | 287 |
| 9 | 89 | 190 | 236 |
