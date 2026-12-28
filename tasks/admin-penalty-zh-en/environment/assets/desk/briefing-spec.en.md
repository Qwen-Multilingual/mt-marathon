# Matter portal, tracker and board deck: English specification

**Issued by:** Group Legal Operations, Hedvelt Group AB
**Version:** 2.1, 1 September 2026
**Applies to:** English matter records imported into the Group legal portal (JSON), deadline trackers shown on the Group legal dashboard (Excel) and board briefing decks (PowerPoint) prepared by Group companies.

> **Header notes.** The portal, the dashboard and the deck show each field, cell or box on its own: a dashboard tile shows one tracker cell, a mobile alert shows one portal field, and a board member may see one deck box on a shared screen. A reader must understand each unit without the rest of the record. Where a unit says that someone must, may or will do something, name that party (Hedvelt China, the Bureau, the hearing officer, the Group board, outside counsel). Where a unit gives a period, state the event it runs from. Limits are hard: the portal rejects the whole batch if one field is over its limit; the dashboard cuts a cell at its limit without warning; the deck template does not shrink text.

## 1. Counting rule

- Every character counts 1: letters, digits, spaces, punctuation and symbols.
- Leading and trailing spaces count. Limited texts contain no line breaks.
- A text at its limit is accepted; one character over is not.

*Example:* `Vendor X signs by 4 May.` counts 24.

## 2. Matter portal record (JSON)

The record keeps `matter_id`, `locale`, `matter` and `notifications`, in that order. Set `locale` to `en-GB`. The portal rejects unknown fields. Notifications keep their `id`, `status` and `sent_at`; the portal stores sent notifications as the archive of what was sent and never re-sends them.

| Field | Limit |
|---|---|
| `matter.title` | 95 |
| `matter.authority` | 185 |
| `matter.case_ref` | 40 |
| `matter.stage` | 145 |
| `matter.allegation` | 300 |
| `matter.legal_basis` | 80 |
| `matter.proposed_penalty` | 225 |
| `matter.deadline` | 215 |
| `matter.hearing_note` | 200 |
| `matter.defence_summary` | 225 |
| `matter.evidence_note` | 180 |
| `matter.exposure_note` | 195 |
| `matter.decision_needed` | 170 |
| `matter.next_steps` | 295 |
| `matter.owner` | 80 |
| `notifications[].audience` | 30 |
| `notifications[].subject` | 65 |
| `notifications[].body` | 400 |

## 3. Deadlines tracker (Excel)

- Keep the sheet layout: title and subtitle rows, the header row, one row per action, columns A to J.
- Column A (ID) and column J (limits) are copied as they stand.
- Columns B (action), E (period), G (if missed) and I (notes): the limit for each row is in its column J, written as letter and number (`B 175` means column B of that row may hold 175 characters). A cell holding only a dash has no limit.
- Column C (who acts): 45. Column D (to whom or where): 60.
- Column F (deadline): a date written as `9 May 2025 (Fri)`, or `TBC` where the date is not yet known.
- Column H (status): exactly one of `Open`, `In progress`, `Done`, `Awaiting Group decision`, `Awaiting the Bureau`.

## 4. Board briefing deck (PowerPoint)

| Text | Limit |
|---|---|
| shape `Headline` | 95 |
| shapes `Point 1` and `Point 2` | 200 |
| presenter notes | no limit |

Keep the slide order and the shape names.
